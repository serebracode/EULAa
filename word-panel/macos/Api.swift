import AppKit
import UniformTypeIdentifiers

// What the panel may ask of this computer. Every call is asked for by the page and answered in
// full: the helper keeps no state of its own beyond the keychain.
final class Api {
    static let roles = ["contract", "invoice", "act"]

    let library: LibraryStore
    let port: UInt16
    let manifest: URL?
    let apiOrigin: String
    let selftest: SelfTest
    // Whether documents and folders may be opened in Word or Finder: the helper as an app does,
    // the same helper started by a script does not.
    let opens: Bool

    init(library: LibraryStore, port: UInt16, manifest: URL?, apiOrigin: String = GitHub.origin, opens: Bool = true) {
        self.library = library
        self.port = port
        self.manifest = manifest
        self.apiOrigin = apiOrigin
        self.selftest = SelfTest(library: library)
        self.opens = opens
    }

    func call(_ request: HttpRequest) -> HttpResponse {
        do { return try route(request) }
        catch let error as HelperError { return failure(error) }
        catch { return .json(["ok": false, "code": "internal", "error": String(describing: error)], status: 500) }
    }

    private func failure(_ error: HelperError) -> HttpResponse {
        let statuses = ["request": 400, "path": 400, "name": 400, "token": 400, "cancelled": 400, "target": 400, "denied": 403, "missing": 404, "size": 413,
                        "auth": 401, "forbidden": 403, "changed": 409, "branch": 422]
        return .json(["ok": false, "code": error.code, "error": error.description], status: statuses[error.code] ?? 500)
    }

    func status() throws -> [String: Any] {
        let certificate = try LocalIdentity.info()
        let formatter = ISO8601DateFormatter()
        let word = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Word").flatMap { Bundle(url: $0) }
        let rights = (try? library.list("rights")) ?? []
        return [
            "service": helperName, "version": helperVersion, "origin": "https://localhost:\(port)",
            "library": library.root.path, "selftest": selftest.enabled,
            "templates": Api.roles.filter { library.exists("templates/\($0).docx") },
            "rights": rights.filter { text($0, "name").hasSuffix(".docx") }.count,
            "certificate": ["subject": certificate?.subject ?? "", "expires": certificate.map { formatter.string(from: $0.expires) } ?? "",
                            "daysLeft": certificate.map { Int(($0.expires.timeIntervalSinceNow / 86400).rounded(.down)) } ?? -1, "trusted": LocalIdentity.isTrusted()],
            "manifest": ["path": WordManifest.target.path, "installed": FileManager.default.fileExists(atPath: WordManifest.target.path),
                         "current": manifest.map { WordManifest.isCurrent($0) } ?? false],
            "word": ["installed": word != nil, "version": word?.object(forInfoDictionaryKey: "CFBundleShortVersionString") as? String ?? ""],
        ]
    }

    private func route(_ request: HttpRequest) throws -> HttpResponse {
        let input = request.body.isEmpty ? [:] : asObject(try jsonObject(request.body))
        switch request.method + " " + request.path {
        case "GET /api/status", "POST /api/status", "GET /health":
            return .json(try status())
        case "POST /api/library/list":
            return .json(["ok": true, "entries": try library.list(text(input, "dir"))])
        case "POST /api/library/read":
            let path = try required(input, "path")
            return .json(["ok": true, "path": path, "content": try library.read(path).base64EncodedString()])
        case "POST /api/library/write":
            try library.write(try required(input, "path"), try payload(input, "content"))
            return .json(["ok": true])
        case "POST /api/library/remove":
            try library.remove(try required(input, "path"))
            return .json(["ok": true])
        case "POST /api/library/backup":
            return .json(["ok": true, "path": try library.backup(including: input["output"] as? Bool ?? false).path])
        case "POST /api/library/open":
            return .json(try open(input))
        case "POST /api/library/output":
            return .json(try output(input))
        case "POST /api/pick":
            return .json(try pick(input))
        case "POST /api/token/set", "POST /api/token/has", "POST /api/token/delete":
            return .json(try token(request.path, input))
        case "POST /api/github/probe", "POST /api/github/tree", "POST /api/github/download", "POST /api/github/upload", "POST /api/github/remove":
            return .json(try github(request.path, input))
        case "POST /api/selftest/push", "POST /api/selftest/pull", "POST /api/selftest/post", "POST /api/selftest/take":
            return try selfTest(request.path, input)
        default:
            throw problem("missing", "Локальный API не знает команду \(request.method) \(request.path).")
        }
    }

    // The commands and the answers of the self-check; only while the library says so.
    private func selfTest(_ path: String, _ input: [String: Any]) throws -> HttpResponse {
        guard selftest.enabled else { throw problem("missing", "Режим самопроверки выключен: в библиотеке нет файла state/selftest.json.") }
        switch path {
        case "/api/selftest/push": return .json(["ok": true, "id": selftest.push(input)])
        case "/api/selftest/pull": return .json(["ok": true, "command": selftest.pull(from: text(input, "document"), inWord: input["inWord"] as? Bool).map { $0 as Any } ?? NSNull()])
        case "/api/selftest/post": selftest.post(input); return .json(["ok": true])
        default: return .json(["ok": true, "result": selftest.take().map { $0 as Any } ?? NSNull()])
        }
    }

    // Opening a file of the library in Word, or showing the library or a file of it in Finder.
    private func open(_ input: [String: Any]) throws -> [String: Any] {
        let reveal = input["reveal"] as? Bool ?? false
        let target: URL
        if text(input, "dir").isEmpty && text(input, "path").isEmpty { target = library.root }
        else { target = try library.url(text(input, "dir").isEmpty ? required(input, "path") : text(input, "dir")) }
        guard opens else { return ["ok": true, "path": target.path, "opened": false] }
        if reveal { onMain { _ in NSWorkspace.shared.activateFileViewerSelecting([target]) } } else { try openInWord([target]) }
        return ["ok": true, "path": target.path, "opened": true]
    }

    // Built documents go to the library; Word opens them contract first.
    private func output(_ input: [String: Any]) throws -> [String: Any] {
        guard let files = input["files"] as? [[String: Any]], !files.isEmpty else { throw problem("request", "В запросе нет документов.") }
        let written = try library.writeOutput(folder: try required(input, "folder"), files: files.map { (try required($0, "name"), try payload($0, "content")) })
        let open = opens && (input["open"] as? Bool ?? false)
        if open { try openInWord(written.reversed()) }
        return ["ok": true, "files": written.map { $0.path }, "opened": open]
    }

    private func openInWord(_ urls: [URL]) throws {
        guard !urls.isEmpty else { return }
        guard let word = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Word") else { throw problem("word", "Microsoft Word не найден на этом компьютере.") }
        var failure: Error?
        onMain { done in
            let configuration = NSWorkspace.OpenConfiguration()
            configuration.activates = true
            NSWorkspace.shared.open(urls, withApplicationAt: word, configuration: configuration) { _, error in failure = error; done() }
        }
        if let failure { throw problem("word", "Не удалось открыть документы в Word: \(failure.localizedDescription)") }
    }

    // A file or folder chosen by the user in a system dialog.
    private func pick(_ input: [String: Any]) throws -> [String: Any] {
        guard opens else { throw problem("cancelled", "Выбор файла доступен только в помощнике-приложении.") }
        let folder = input["folder"] as? Bool ?? false
        var picked: [String: Any] = [:]
        onMain { done in
            let panel = NSOpenPanel()
            panel.canChooseFiles = !folder
            panel.canChooseDirectories = folder
            panel.canCreateDirectories = folder
            panel.allowsMultipleSelection = false
            panel.prompt = "Выбрать"
            panel.message = folder ? "Папка библиотеки License Builder" : "Документ Word для библиотеки License Builder"
            if !folder { panel.allowedContentTypes = [UTType(filenameExtension: "docx") ?? .data] }
            guard panel.runModal() == .OK, let url = panel.url else { done(); return }
            var result: [String: Any] = ["name": url.lastPathComponent, "path": url.path]
            if !folder, let data = try? Data(contentsOf: url), data.count <= LibraryStore.maxBytes { result["content"] = data.base64EncodedString() }
            picked = result
            done()
        }
        guard !picked.isEmpty else { throw problem("cancelled", "Ничего не выбрано.") }
        return picked
    }

    // Whether a record of another build of the helper stayed in the keychain, unused: the page says so.
    private static func saved(_ replaced: Bool) -> [String: Any] { ["ok": true, "stayed": !replaced] }

    private func token(_ path: String, _ input: [String: Any]) throws -> [String: Any] {
        let repo = try GitHub.normalize(try required(input, "repo"))
        let account = KeychainStore.account(for: repo)
        switch path {
        case "/api/token/set":
            let token = try required(input, "token")
            guard token.count <= 255, !token.contains(where: { $0.isWhitespace || $0.isNewline }) else { throw problem("token", "Токен выглядит неверно: в нём не должно быть пробелов.") }
            return Api.saved(try KeychainStore.write(account, token))
        case "/api/token/has":
            return ["ok": true, "present": try KeychainStore.read(account) != nil]
        default:
            return Api.saved(try KeychainStore.delete(account))
        }
    }

    // GitHub is reached with the token of this repository, and for library files only.
    private func github(_ path: String, _ input: [String: Any]) throws -> [String: Any] {
        let repo = try GitHub.normalize(try required(input, "repo"))
        let client = try GitHub(repo: repo, branch: try required(input, "branch"), token: KeychainStore.read(KeychainStore.account(for: repo)) ?? "", origin: apiOrigin)
        switch path {
        case "/api/github/probe":
            return ["ok": true, "repository": try client.probe()]
        case "/api/github/tree":
            return ["ok": true, "files": try client.tree()]
        case "/api/github/download":
            return ["ok": true, "content": try client.download(try required(input, "path")).base64EncodedString()]
        case "/api/github/upload":
            let sha = text(input, "sha")
            return ["ok": true, "sha": try client.upload(try required(input, "path"), data: try payload(input, "content"), sha: sha.isEmpty ? nil : sha, message: text(input, "message"))]
        default:
            try client.remove(try required(input, "path"), sha: try required(input, "sha"), message: text(input, "message"))
            return ["ok": true]
        }
    }
}

// Work that has to happen on the main thread, waited for from a server thread.
func onMain(_ work: @escaping (@escaping () -> Void) -> Void) {
    let done = DispatchSemaphore(value: 0)
    DispatchQueue.main.async { work { done.signal() } }
    done.wait()
}
