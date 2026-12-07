import AppKit
import Network
import Security
import CryptoKit
import Darwin

let port:UInt16 = 43127
struct ProbeError:Error,CustomStringConvertible { let description:String; init(_ s:String){description=s} }
func run(_ program:String,_ args:[String],accepted:Set<Int32> = [0]) throws -> String {
    let p=Process();p.executableURL=URL(fileURLWithPath:program);p.arguments=args
    let out=Pipe();p.standardOutput=out;p.standardError=out;try p.run()
    let data=out.fileHandleForReading.readDataToEndOfFile();p.waitUntilExit()
    guard accepted.contains(p.terminationStatus) else { throw ProbeError("Не удалось подготовить локальное подключение: "+String(data:data,encoding:.utf8)!.prefix(800)) }
    return String(data:data,encoding:.utf8) ?? ""
}
func prepareCertificate(_ folder:URL) throws {
    let fm=FileManager.default
    try fm.createDirectory(at:folder,withIntermediateDirectories:true,attributes:[.posixPermissions:0o700])
    if fm.fileExists(atPath:folder.appendingPathComponent("identity.p12").path) { return }
    let config="""
    [req]
    distinguished_name=dn
    x509_extensions=ext
    prompt=no
    [dn]
    CN=License Builder Local Panel Probe
    [ext]
    subjectAltName=DNS:localhost,IP:127.0.0.1
    basicConstraints=critical,CA:FALSE
    keyUsage=critical,digitalSignature,keyEncipherment
    extendedKeyUsage=serverAuth
    """
    try config.write(to:folder.appendingPathComponent("openssl.cnf"),atomically:true,encoding:.utf8)
    let password=UUID().uuidString+UUID().uuidString
    _=try run("/usr/bin/openssl",["req","-x509","-newkey","rsa:2048","-nodes","-sha256","-days","30","-config",folder.appendingPathComponent("openssl.cnf").path,"-keyout",folder.appendingPathComponent("key.pem").path,"-out",folder.appendingPathComponent("cert.pem").path])
    _=try run("/usr/bin/openssl",["pkcs12","-export","-inkey",folder.appendingPathComponent("key.pem").path,"-in",folder.appendingPathComponent("cert.pem").path,"-out",folder.appendingPathComponent("identity.p12").path,"-passout","pass:"+password])
    try password.write(to:folder.appendingPathComponent("password"),atomically:true,encoding:.utf8)
    for name in ["key.pem","identity.p12","password"] { try fm.setAttributes([.posixPermissions:0o600],ofItemAtPath:folder.appendingPathComponent(name).path) }
}
let policy="default-src 'none'; script-src 'self' 'unsafe-eval'; style-src 'self' 'unsafe-inline'; connect-src 'self'; img-src 'self' data:; frame-src 'self'; font-src 'self'; object-src 'none'; base-uri 'none'; form-action 'none'"
final class LocalServer {
    let listener:NWListener
    let root:URL
    let queue=DispatchQueue(label:"LicenseBuilder.local.probe")
    let log:(String)->Void
    init(root:URL,credentials:URL,log:@escaping(String)->Void) throws {
        self.root=root.resolvingSymlinksInPath();self.log=log
        let data=try Data(contentsOf:credentials.appendingPathComponent("identity.p12"))
        let password=try String(contentsOf:credentials.appendingPathComponent("password"),encoding:.utf8)
        var imported:CFArray?
        let status=SecPKCS12Import(data as CFData,[kSecImportExportPassphrase as String:password,kSecImportToMemoryOnly as String:true] as CFDictionary,&imported)
        guard status==errSecSuccess,let first=(imported as? [[String:Any]])?.first,let item=first[kSecImportItemIdentity as String] else { throw ProbeError("Не удалось прочитать локальный сертификат: \(status)") }
        let identity=item as! SecIdentity
        let tls=NWProtocolTLS.Options();sec_protocol_options_set_local_identity(tls.securityProtocolOptions,sec_identity_create(identity)!)
        sec_protocol_options_set_min_tls_protocol_version(tls.securityProtocolOptions,.TLSv12)
        let options=NWParameters(tls:tls,tcp:NWProtocolTCP.Options())
        options.requiredLocalEndpoint = .hostPort(host:"127.0.0.1",port:NWEndpoint.Port(rawValue:port)!)
        listener=try NWListener(using:options)
        listener.stateUpdateHandler={state in
            if case .ready=state {log("READY https://localhost:\(port)")}
            if case .failed(let error)=state {log("ERROR \(error)")}
        }
        listener.newConnectionHandler={ [weak self] connection in self?.accept(connection) }
    }
    func start(){listener.start(queue:queue)}
    func stop(){listener.cancel()}
    func accept(_ connection:NWConnection) {
        connection.start(queue:queue)
        let timeout=DispatchWorkItem {connection.cancel()};queue.asyncAfter(deadline:.now()+8,execute:timeout)
        receive(connection,buffer:Data(),timeout:timeout)
    }
    func receive(_ c:NWConnection,buffer:Data,timeout:DispatchWorkItem) {
        c.receive(minimumIncompleteLength:1,maximumLength:16384) { [weak self] data,_,complete,error in
            guard let self=self else{return};var bytes=buffer;if let data=data {bytes.append(data)}
            if bytes.count>16384 {timeout.cancel();self.reply(c,code:431,type:"text/plain",data:Data());return}
            if let header=String(data:bytes,encoding:.utf8),header.contains("\r\n\r\n") {timeout.cancel();self.handle(c,header:header);return}
            if complete || error != nil {timeout.cancel();c.cancel();return}
            self.receive(c,buffer:bytes,timeout:timeout)
        }
    }
    func handle(_ c:NWConnection,header:String) {
        let lines=header.components(separatedBy:"\r\n"),first=lines[0].components(separatedBy:" ")
        guard first.count==3, ["GET","HEAD"].contains(first[0]) else {reply(c,code:405,type:"text/plain",data:Data());return}
        let hosts=lines.dropFirst().filter{$0.lowercased().hasPrefix("host:")}.map{String($0.dropFirst(5)).trimmingCharacters(in:.whitespaces).lowercased()}
        guard hosts.count==1,["localhost:\(port)","127.0.0.1:\(port)"].contains(hosts[0]) else {reply(c,code:403,type:"text/plain",data:Data());return}
        guard let path=first[1].components(separatedBy:"?")[0].removingPercentEncoding,path.hasPrefix("/"),!path.contains("\\"),!path.contains("\0"),!path.split(separator:"/").contains(where:{$0==".." || $0.hasPrefix(".")}) else {reply(c,code:403,type:"text/plain",data:Data());return}
        if path=="/health" {reply(c,code:200,type:"application/json",data:Data("{\"service\":\"LicenseBuilderLocalProbe\",\"version\":\"0.1.0\"}".utf8),head:first[0]=="HEAD");return}
        let relative=path=="/" ? "index.html" : String(path.dropFirst())
        let file=root.appendingPathComponent(relative).resolvingSymlinksInPath()
        guard file.path.hasPrefix(root.path+"/"),let type=["html":"text/html; charset=utf-8","js":"text/javascript; charset=utf-8","css":"text/css; charset=utf-8","json":"application/json","xml":"application/xml","png":"image/png","md":"text/plain; charset=utf-8"][file.pathExtension],let data=try? Data(contentsOf:file),data.count<8_000_000 else {log("MISSING "+String(path.prefix(140)));reply(c,code:404,type:"text/plain",data:Data());return}
        log("LOCAL "+String(path.prefix(140)));reply(c,code:200,type:type,data:data,head:first[0]=="HEAD")
    }
    func reply(_ c:NWConnection,code:Int,type:String,data:Data,head:Bool=false) {
        let header="HTTP/1.1 \(code) \(code==200 ? "OK" : "Rejected")\r\nContent-Type: \(type)\r\nContent-Length: \(data.count)\r\nContent-Security-Policy: \(policy)\r\nX-Content-Type-Options: nosniff\r\nReferrer-Policy: no-referrer\r\nCache-Control: no-store\r\nConnection: close\r\n\r\n"
        var response=Data(header.utf8);if !head{response.append(data)}
        c.send(content:response,completion:.contentProcessed{_ in c.cancel()})
    }
}
final class Setup:NSObject,NSApplicationDelegate,NSWindowDelegate {
    var window:NSWindow!,server:LocalServer?
    let status=NSTextField(wrappingLabelWithString:"Подготовьте локальное подключение. Готовый License Builder 2.7 не изменяется.")
    let directory=FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Application Support/LicenseBuilderPanelProbe")
    var web:URL {Bundle.main.resourceURL!.appendingPathComponent("web")}
    var manifest:URL {FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Containers/com.microsoft.Word/Data/Documents/wef/LicenseBuilderLocalProbe.xml")}
    func applicationDidFinishLaunching(_ notification:Notification) {
        status.maximumNumberOfLines=5;status.isSelectable=true
        window=NSWindow(contentRect:NSRect(x:0,y:0,width:500,height:420),styleMask:[.titled,.closable],backing:.buffered,defer:false);window.title="Локальная панель · проверка";window.delegate=self
        let heading=NSTextField(wrappingLabelWithString:"Панель внутри Word без внешнего сайта");heading.font = .boldSystemFont(ofSize:18)
        let explanation=NSTextField(wrappingLabelWithString:"Подготовка добавит отдельную тестовую надстройку Word и доверие сертификату только для localhost. macOS может запросить подтверждение. Сервер работает, пока открыто это окно.");explanation.font = .systemFont(ofSize:13)
        let stack=NSStackView(views:[heading,explanation,button("1. Подготовить подключение",#selector(prepare)),button("2. Запустить локальную панель",#selector(start)),status,button("Удалить тестовое подключение",#selector(remove))]);stack.orientation = .vertical;stack.spacing=14;stack.alignment = .leading;stack.translatesAutoresizingMaskIntoConstraints=false;window.contentView!.addSubview(stack)
        NSLayoutConstraint.activate([stack.leadingAnchor.constraint(equalTo:window.contentView!.leadingAnchor,constant:24),stack.trailingAnchor.constraint(equalTo:window.contentView!.trailingAnchor,constant:-24),stack.topAnchor.constraint(equalTo:window.contentView!.topAnchor,constant:24),heading.widthAnchor.constraint(equalTo:stack.widthAnchor),explanation.widthAnchor.constraint(equalTo:stack.widthAnchor),status.widthAnchor.constraint(equalTo:stack.widthAnchor)])
        window.center();window.makeKeyAndOrderFront(nil);NSApp.activate(ignoringOtherApps:true)
    }
    func button(_ title:String,_ action:Selector)->NSButton{let b=NSButton(title:title,target:self,action:action);b.bezelStyle = .rounded;return b}
    @objc func prepare(){do{
        try prepareCertificate(directory)
        let keychain=FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Keychains/login.keychain-db").path
        _=try run("/usr/bin/security",["add-trusted-cert","-r","trustRoot","-p","ssl","-s","localhost","-k",keychain,directory.appendingPathComponent("cert.pem").path])
        try FileManager.default.createDirectory(at:manifest.deletingLastPathComponent(),withIntermediateDirectories:true)
        let data=try Data(contentsOf:Bundle.main.resourceURL!.appendingPathComponent("manifest.xml"));try data.write(to:manifest,options:.atomic)
        status.stringValue="Готово. Запустите панель, перезапустите Word и выберите «Главная → Надстройки → License Builder · локальная панель»."
    }catch{status.stringValue=String(describing:error)}}
    @objc func start(){do{
        if server != nil {status.stringValue="Сервер уже работает. Окно оставьте открытым, затем откройте надстройку в Word.";return}
        guard FileManager.default.fileExists(atPath:manifest.path) else{throw ProbeError("Сначала нажмите «Подготовить подключение».")}
        server=try LocalServer(root:web,credentials:directory,log:{ [weak self] message in DispatchQueue.main.async{if message.hasPrefix("READY"){self?.status.stringValue="Локальная панель запущена. Оставьте это окно открытым. Теперь откройте тестовую надстройку в Word."};if message.hasPrefix("ERROR"){self?.status.stringValue=message;self?.server?.stop();self?.server=nil}}});server!.start()
    }catch{status.stringValue=String(describing:error)}}
    @objc func remove(){do{
        server?.stop();server=nil
        let cert=directory.appendingPathComponent("cert.pem")
        if FileManager.default.fileExists(atPath:cert.path){
            let der=try run("/usr/bin/openssl",["x509","-in",cert.path,"-fingerprint","-sha256","-noout"])
            guard let fingerprint=der.components(separatedBy:"=").last?.trimmingCharacters(in:.whitespacesAndNewlines).replacingOccurrences(of:":",with:""),fingerprint.count==64 else{throw ProbeError("Не удалось определить тестовый сертификат.")}
            _=try run("/usr/bin/security",["delete-certificate","-t","-Z",fingerprint,FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Keychains/login.keychain-db").path],accepted:[0,44])
        }
        if FileManager.default.fileExists(atPath:manifest.path){try FileManager.default.removeItem(at:manifest)}
        if FileManager.default.fileExists(atPath:directory.path){try FileManager.default.removeItem(at:directory)}
        status.stringValue="Тестовое подключение удалено. Если Word помнит его в меню, перезапустите Word. Рабочий билдер не затронут."
    }catch{status.stringValue=String(describing:error)}}
    func windowWillClose(_ notification:Notification){server?.stop();NSApp.terminate(nil)}
}
umask(0o077)
do {
    let args=CommandLine.arguments
    if args.count==3 && args[1]=="--certificate"{try prepareCertificate(URL(fileURLWithPath:args[2]));print("Certificate prepared; trust stores unchanged");exit(0)}
    if args.count==4 && args[1]=="--serve"{let server=try LocalServer(root:URL(fileURLWithPath:args[2]),credentials:URL(fileURLWithPath:args[3]),log:{print($0);fflush(stdout)});server.start();dispatchMain()}
    guard args.count==1 else{throw ProbeError("Неверные параметры запуска")}
    let app=NSApplication.shared;app.setActivationPolicy(.regular);let delegate=Setup();app.delegate=delegate;app.run()
}catch{fputs(String(describing:error)+"\n",stderr);exit(1)}
