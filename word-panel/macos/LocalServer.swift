import Foundation
import CryptoKit
import Network
import Security

struct HttpRequest {
    var method = ""
    var path = ""
    var headers: [String: String] = [:]
    var body = Data()
    func header(_ name: String) -> String { headers[name.lowercased()] ?? "" }
}

struct HttpResponse {
    let status: Int
    let type: String
    let data: Data
    let headOnly: Bool

    static func json(_ value: Any, status: Int = 200) -> HttpResponse { HttpResponse(status: status, type: "application/json; charset=utf-8", data: jsonData(value), headOnly: false) }

    static func refused(_ status: Int, _ message: String) -> HttpResponse {
        .json(["ok": false, "code": "refused", "error": message], status: status)
    }
}

// The page talks to this origin and to nothing else; documents never leave the computer through it.
// frame-ancestors, rather than X-Frame-Options, leaves the frames office.js makes for itself alone.
let pagePolicy = "default-src 'none'; script-src 'self' 'unsafe-eval'; style-src 'self' 'unsafe-inline'; connect-src 'self'; img-src 'self' data:; frame-src 'self'; font-src 'self'; object-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'self'"
let fileTypes = ["html": "text/html; charset=utf-8", "js": "text/javascript; charset=utf-8", "css": "text/css; charset=utf-8", "json": "application/json; charset=utf-8",
                 "xml": "application/xml", "png": "image/png", "gif": "image/gif", "svg": "image/svg+xml", "ico": "image/x-icon", "map": "application/json",
                 "txt": "text/plain; charset=utf-8", "md": "text/plain; charset=utf-8", "woff": "font/woff", "woff2": "font/woff2"]

// A small HTTPS server on the loopback interface: the panel's files, and a local API that
// answers the panel alone.
final class LocalServer {
    static let defaultPort: UInt16 = 43127
    static let maxBody = 96 * 1024 * 1024
    static let maxFile = 16_000_000

    let port: UInt16
    var origin: String { "https://localhost:\(port)" }
    private let api: (HttpRequest) -> HttpResponse
    private let log: (String) -> Void
    private let queue = DispatchQueue(label: "com.serebracode.licensebuilder.helper.server", qos: .userInitiated)
    private let workers = DispatchQueue(label: "com.serebracode.licensebuilder.helper.workers", attributes: .concurrent)
    private var listener: NWListener?
    private let root: URL

    init(port: UInt16, web: URL, identity: SecIdentity, log: @escaping (String) -> Void, api: @escaping (HttpRequest) -> HttpResponse) {
        self.port = port
        self.root = web.resolvingSymlinksInPath()
        self.log = log
        self.api = api
        let tls = NWProtocolTLS.Options()
        sec_protocol_options_set_local_identity(tls.securityProtocolOptions, sec_identity_create(identity)!)
        sec_protocol_options_set_min_tls_protocol_version(tls.securityProtocolOptions, .TLSv12)
        let options = NWParameters(tls: tls, tcp: NWProtocolTCP.Options())
        options.requiredLocalEndpoint = .hostPort(host: "127.0.0.1", port: NWEndpoint.Port(rawValue: port)!)
        listener = try? NWListener(using: options)
    }

    // Serves until stopped; fails at once when the port is taken.
    func start() throws {
        guard let listener else { throw problem("port", "Не удалось открыть локальный порт \(port).") }
        // The listener reports on its own queue; the outcome is read back there.
        let outcome = Outcome()
        let reported = DispatchSemaphore(value: 0)
        let port = self.port
        listener.stateUpdateHandler = { [log] state in
            switch state {
            case .ready: log("READY https://localhost:\(port)")
            case .failed(let error), .waiting(let error):
                outcome.failure = "Локальный порт \(port) недоступен: \(error)"
                log("ERROR \(error)")
            default: return
            }
            reported.signal()
        }
        listener.newConnectionHandler = { [weak self] connection in self?.accept(connection) }
        listener.start(queue: queue)
        guard reported.wait(timeout: .now() + 8) == .success else { listener.cancel(); throw problem("port", "Локальный сервер не запустился.") }
        let failure = queue.sync { outcome.failure }
        if let failure { listener.cancel(); throw problem("port", failure) }
    }

    private final class Outcome { var failure: String? }

    func stop() { listener?.cancel() }

    private func accept(_ connection: NWConnection) {
        connection.start(queue: queue)
        let timeout = DispatchWorkItem { connection.cancel() }
        queue.asyncAfter(deadline: .now() + 180, execute: timeout)
        receive(connection, buffer: Data(), timeout: timeout)
    }

    private func receive(_ connection: NWConnection, buffer: Data, timeout: DispatchWorkItem) {
        connection.receive(minimumIncompleteLength: 1, maximumLength: 1 << 16) { [weak self] data, _, complete, error in
            guard let self else { return }
            var bytes = buffer
            if let data { bytes.append(data) }
            let limit = LocalServer.maxBody + 65536
            if bytes.count > limit {
                timeout.cancel()
                self.send(connection, response: .refused(413, "Слишком большой запрос."))
                return
            }
            if let range = bytes.range(of: Data("\r\n\r\n".utf8)), let head = String(data: bytes[..<range.lowerBound], encoding: .utf8) {
                let length = LocalServer.contentLength(head)
                if length > LocalServer.maxBody {
                    timeout.cancel()
                    self.send(connection, response: .refused(413, "Слишком большой запрос."))
                    return
                }
                let body = bytes.subdata(in: range.upperBound..<bytes.count)
                if body.count >= length {
                    timeout.cancel()
                    self.dispatch(connection, head: head, body: Data(body.prefix(length)))
                    return
                }
            }
            if complete || error != nil { timeout.cancel(); connection.cancel(); return }
            self.receive(connection, buffer: bytes, timeout: timeout)
        }
    }

    private static func contentLength(_ head: String) -> Int {
        for line in head.components(separatedBy: "\r\n") {
            let name = line.prefix(15).lowercased()
            if name == "content-length:" { return Int(line.dropFirst(15).trimmingCharacters(in: .whitespaces)) ?? 0 }
        }
        return 0
    }

    // Whether every request is reported, one line each, as the scripted helper is asked to (LB_TRACE=1):
    // what was asked for and where the browser said it came from. Never a query string or a body.
    private static let trace = ProcessInfo.processInfo.environment["LB_TRACE"] == "1"

    private func dispatch(_ connection: NWConnection, head: String, body: Data) {
        guard var request = LocalServer.parse(head) else {
            send(connection, response: .refused(400, "Неправильный запрос."))
            return
        }
        request.body = body
        workers.async { [weak self] in
            guard let self else { return }
            let response = self.answer(request)
            if LocalServer.trace {
                let origin = request.header("origin"), referer = request.header("referer"), site = request.header("sec-fetch-site")
                self.log("TRACE \(request.method) \(request.path) → \(response.status) origin=\(origin.isEmpty ? "-" : origin) referer=\(referer.isEmpty ? "-" : "present") site=\(site.isEmpty ? "-" : site) ua=\(request.header("user-agent").prefix(60))")
            }
            self.send(connection, response: response)
        }
    }

    private static func parse(_ head: String) -> HttpRequest? {
        var lines = head.components(separatedBy: "\r\n")
        let first = lines.removeFirst().components(separatedBy: " ")
        guard first.count == 3 else { return nil }
        var request = HttpRequest()
        request.method = first[0]
        let target = first[1].split(separator: "?", maxSplits: 1).map(String.init)
        request.path = target[0].removingPercentEncoding ?? target[0]
        for line in lines {
            guard let colon = line.firstIndex(of: ":") else { continue }
            request.headers[String(line[..<colon]).lowercased()] = String(line[line.index(after: colon)...]).trimmingCharacters(in: .whitespaces)
        }
        return request
    }

    private func answer(_ request: HttpRequest) -> HttpResponse {
        // The name the page is called by is the name this server answers to: nothing else resolves here.
        guard ["localhost:\(port)", "127.0.0.1:\(port)"].contains(request.header("host").lowercased()) else { return .refused(403, "Этот адрес не обслуживается.") }
        if request.path.hasPrefix("/api/") || request.path == "/health" {
            guard request.header("origin") == origin || request.header("referer").hasPrefix(origin + "/") else {
                return .refused(403, "Локальный API доступен только панели License Builder.")
            }
            return api(request)
        }
        return page(request)
    }

    private func page(_ request: HttpRequest) -> HttpResponse {
        guard request.method == "GET" || request.method == "HEAD" else { return .refused(405, "Файлы панели только читаются.") }
        let relative = request.path == "/" ? "index.html" : String(request.path.dropFirst())
        let parts = relative.split(separator: "/", omittingEmptySubsequences: false).map(String.init)
        guard relative.hasPrefix("/") == false, !parts.contains(where: { $0.isEmpty || $0.hasPrefix(".") || $0.contains("\\") }),
              let type = fileTypes[String(relative.split(separator: ".").last ?? "").lowercased()] else { return .refused(404, "Файл не найден.") }
        let file = root.appendingPathComponent(relative).resolvingSymlinksInPath()
        guard file.path.hasPrefix(root.path + "/"), let data = try? Data(contentsOf: file), data.count < LocalServer.maxFile else {
            log("MISSING " + String(request.path.prefix(140)))
            return .refused(404, "Файл не найден.")
        }
        return HttpResponse(status: 200, type: type, data: data, headOnly: request.method == "HEAD")
    }

    private func send(_ connection: NWConnection, response: HttpResponse) {
        let reasons: [Int: String] = [200: "OK", 400: "Bad Request", 403: "Forbidden", 404: "Not Found", 405: "Method Not Allowed", 413: "Too Large", 500: "Server Error"]
        let header = "HTTP/1.1 \(response.status) \(reasons[response.status] ?? "Error")\r\nContent-Type: \(response.type)\r\nContent-Length: \(response.data.count)\r\nContent-Security-Policy: \(pagePolicy)\r\nX-Content-Type-Options: nosniff\r\nReferrer-Policy: no-referrer\r\nCache-Control: no-store\r\nConnection: close\r\n\r\n"
        var bytes = Data(header.utf8)
        if !response.headOnly { bytes.append(response.data) }
        connection.send(content: bytes, completion: .contentProcessed { _ in connection.cancel() })
    }
}
