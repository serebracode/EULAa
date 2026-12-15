import Foundation

// GitHub as the helper talks to it. The token goes to api.github.com only, and never appears in
// an error, a log line or a reply to the page.
struct GitHub {
    static let origin = "https://api.github.com"
    // What makes up the library on GitHub, the same files the page keeps in its plan.
    static let scope = "^(templates/[^/]+\\.docx|rights/[^/]+\\.docx|rights/catalogue\\.json|state/settings\\.json)$"

    let repo: String
    let branch: String
    let token: String
    let origin: String

    static func normalize(_ repo: String) throws -> String {
        let repository = repo.trimmingCharacters(in: .whitespacesAndNewlines)
        guard repository.range(of: "^[A-Za-z0-9][A-Za-z0-9-]*/[A-Za-z0-9][A-Za-z0-9_.-]*$", options: .regularExpression) != nil else {
            throw problem("target", "Неверное имя репозитория: ожидается владелец/имя.")
        }
        return repository
    }

    // The origin is GitHub's own; the loopback form exists for the tests of the helper alone.
    init(repo: String, branch: String, token: String, origin: String = GitHub.origin) throws {
        let repository = try GitHub.normalize(repo)
        guard branch.range(of: "^[A-Za-z0-9][A-Za-z0-9._/-]*$", options: .regularExpression) != nil else { throw problem("target", "Неверное имя ветки.") }
        guard !["main", "master"].contains(branch.lowercased()), !["licensebuilder", "eulaa"].contains(repository.split(separator: "/").last?.lowercased() ?? "") else {
            throw problem("target", "Основная ветка и репозиторий с программой запрещены.")
        }
        guard !token.isEmpty, !token.contains(where: { $0.isWhitespace || $0.isNewline }) else { throw problem("token", "Сначала сохраните токен GitHub в связку ключей.") }
        guard origin == GitHub.origin || origin.range(of: "^https://localhost:[0-9]{4,5}$", options: .regularExpression) != nil else {
            throw problem("target", "GitHub доступен только по своему адресу.")
        }
        self.repo = repository
        self.branch = branch
        self.token = token
        self.origin = origin
    }

    // Only a library file, named the way the library names it.
    static func isScoped(_ path: String) -> Bool {
        LibraryStore.isPlain(path) && path.range(of: scope, options: .regularExpression) != nil
    }

    // Unreserved characters only: a ready set of the system with a character taken out of it keeps
    // that character allowed on recent macOS.
    private static let unreserved = CharacterSet(charactersIn: "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~")
    private static func encoded(_ part: String) -> String { part.addingPercentEncoding(withAllowedCharacters: unreserved) ?? "" }

    // The URL is written out in full: a branch name with a slash is one path segment on GitHub's side.
    // Every path segment is encoded as a whole, so that a branch name with a slash stays one segment.
    private func request(_ method: String, _ segments: [String], query: [String: String] = [:], body: Any? = nil, accept: String? = nil) -> URLRequest {
        var address = origin + "/" + segments.map(GitHub.encoded).joined(separator: "/")
        let pairs = query.sorted { $0.key < $1.key }.map { GitHub.encoded($0.key) + "=" + GitHub.encoded($0.value) }
        if !pairs.isEmpty { address += "?" + pairs.joined(separator: "&") }
        var request = URLRequest(url: URL(string: address)!)
        request.httpMethod = method
        if let body { request.httpBody = try? JSONSerialization.data(withJSONObject: body, options: [.sortedKeys]) }
        request.timeoutInterval = 60
        request.setValue("application/vnd.github+json", forHTTPHeaderField: "Accept")
        request.setValue("EULAa/" + helperVersion, forHTTPHeaderField: "User-Agent")
        request.setValue("Bearer " + token, forHTTPHeaderField: "Authorization")
        request.setValue("2022-11-28", forHTTPHeaderField: "X-GitHub-Api-Version")
        if body != nil { request.setValue("application/json", forHTTPHeaderField: "Content-Type") }
        if let accept { request.setValue(accept, forHTTPHeaderField: "Accept") }
        return request
    }

    private func send(_ request: URLRequest) throws -> (status: Int, data: Data) {
        let session = URLSession(configuration: .ephemeral)
        var reply: (Int, Data)?
        var failure: Error?
        let done = DispatchSemaphore(value: 0)
        session.dataTask(with: request) { data, response, error in
            if let error { failure = error } else { reply = ((response as? HTTPURLResponse)?.statusCode ?? 0, data ?? Data()) }
            done.signal()
        }.resume()
        done.wait()
        session.finishTasksAndInvalidate()
        if let failure {
            throw problem("network", (failure as NSError).code == NSURLErrorTimedOut ? "GitHub не ответил вовремя. Попробуйте ещё раз." : "GitHub недоступен: проверьте подключение к интернету.")
        }
        return reply ?? (0, Data())
    }

    // A reply GitHub gives, or the reason in plain words.
    private func checked(_ reply: (status: Int, data: Data), what: String) throws -> [String: Any] {
        switch reply.status {
        case 200...299: return asObject(try? jsonObject(reply.data))
        case 401: throw problem("auth", "GitHub не принял токен: создайте новый тонкий токен и сохраните его заново.")
        case 403: throw problem("forbidden", "У токена нет права записи в репозиторий, или GitHub ограничил число запросов.")
        case 404: throw problem("missing", "GitHub не нашёл \(what): проверьте имя репозитория, ветку и права токена.")
        case 409: throw problem("changed", "Файл на GitHub успел измениться: повторите проверку синхронизации.")
        case 422: throw problem("branch", "GitHub не принял запрос: проверьте, что ветка существует.")
        default: throw problem("github", "GitHub ответил кодом \(reply.status) на запрос (\(what)).")
        }
    }

    // A reply that carries a file or nothing, rather than JSON.
    private func accepted(_ reply: (status: Int, data: Data), what: String) throws {
        if !(200...299 ~= reply.status) { _ = try checked(reply, what: what) }
    }

    // What the repository lets this token do.
    func probe() throws -> [String: Any] {
        let info = try checked(try send(request("GET", repository)), what: "репозиторий")
        let permissions = asObject(info["permissions"])
        return ["name": text(info, "full_name"), "private": info["private"] as? Bool ?? false, "defaultBranch": text(info, "default_branch"),
                "push": permissions["push"] as? Bool ?? false, "pull": permissions["pull"] as? Bool ?? false]
    }

    // Every library file on the branch with its blob SHA.
    func tree() throws -> [String: String] {
        let body = try checked(try send(request("GET", repository + ["git", "trees", branch], query: ["recursive": "1"])), what: "ветку «\(branch)»")
        guard body["truncated"] as? Bool != true, let entries = body["tree"] as? [[String: Any]] else { throw problem("github", "GitHub прислал неполный список файлов ветки.") }
        var files: [String: String] = [:]
        for entry in entries where GitHub.isScoped(text(entry, "path")) && text(entry, "type") == "blob" { files[text(entry, "path")] = text(entry, "sha") }
        return files
    }

    // The repository is two path segments: its owner and its name.
    private var repository: [String] { ["repos"] + repo.split(separator: "/").map(String.init) }

    // The address of one file of the repository.
    private func contents(_ path: String) -> [String] { repository + ["contents"] + path.split(separator: "/").map(String.init) }

    func download(_ path: String) throws -> Data {
        guard GitHub.isScoped(path) else { throw problem("path", "Файл вне библиотеки: \(path).") }
        let reply = try send(request("GET", contents(path), query: ["ref": branch], accept: "application/vnd.github.raw+json"))
        try accepted(reply, what: "файл «\(path)»")
        return reply.data
    }

    // The blob SHA GitHub now holds for the file.
    func upload(_ path: String, data: Data, sha: String?, message: String) throws -> String {
        guard GitHub.isScoped(path) else { throw problem("path", "Файл вне библиотеки: \(path).") }
        var body: [String: Any] = ["message": String(message.prefix(200)), "branch": branch, "content": data.base64EncodedString()]
        if let sha { body["sha"] = sha }
        let reply = try send(request("PUT", contents(path), body: body))
        let saved = asObject(try checked(reply, what: "папку для «\(path)»")["content"])
        guard !text(saved, "sha").isEmpty else { throw problem("github", "GitHub не назвал сохранённый файл.") }
        return text(saved, "sha")
    }

    func remove(_ path: String, sha: String, message: String) throws {
        guard GitHub.isScoped(path) else { throw problem("path", "Файл вне библиотеки: \(path).") }
        let reply = try send(request("DELETE", contents(path), body: ["message": String(message.prefix(200)), "branch": branch, "sha": sha]))
        try accepted(reply, what: "удаление «\(path)»")
    }
}
