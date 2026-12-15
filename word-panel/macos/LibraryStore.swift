import Foundation

// The local library: templates, rights blocks, settings and built documents under one folder.
// The page reaches it one file at a time, by a plain relative path that cannot lead anywhere else.
final class LibraryStore {
    static let maxBytes = 64 * 1024 * 1024
    static let folders = ["templates", "rights", "state", "output"]
    // Where the page may put files; it may remove them everywhere but among the built documents.
    // Backups are made by the helper alone.
    static let writable = ["templates/", "rights/", "state/", "output/"]

    static var standard: URL { FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Documents/LicenseBuilder") }

    let root: URL
    private let manager = FileManager.default

    // The canonical spelling of a folder is known only once the folder is there: macOS writes
    // /tmp for /private/tmp and the like, and a path that does not exist yet has no canonical form.
    init(root: URL) throws {
        try manager.createDirectory(at: root, withIntermediateDirectories: true)
        self.root = root.resolvingSymlinksInPath()
        for name in LibraryStore.folders {
            try manager.createDirectory(at: self.root.appendingPathComponent(name), withIntermediateDirectories: true)
        }
    }

    // A plain relative path: visible names only, no way up or out.
    static func isPlain(_ path: String) -> Bool {
        guard !path.isEmpty, path.utf8.count <= 400 else { return false }
        for part in path.split(separator: "/", omittingEmptySubsequences: false) {
            guard !part.isEmpty, !part.hasPrefix("."), part != ".." else { return false }
            for scalar in part.unicodeScalars {
                if scalar.value < 0x20 || scalar.value == 0x7f || "/\\:*?\"<>|".unicodeScalars.contains(scalar) { return false }
            }
        }
        return true
    }

    func url(_ path: String) throws -> URL {
        guard LibraryStore.isPlain(path) else { throw problem("path", "Недопустимый путь внутри библиотеки.") }
        let file = root.appendingPathComponent(path).resolvingSymlinksInPath()
        // Both are read in the spelling of the moment, so that an alias of a folder is the same folder.
        guard file.path.hasPrefix(root.resolvingSymlinksInPath().path + "/") else { throw problem("path", "Путь выходит за пределы библиотеки.") }
        return file
    }

    private func isFile(_ url: URL) -> Bool {
        var directory: ObjCBool = false
        return manager.fileExists(atPath: url.path, isDirectory: &directory) && !directory.boolValue
    }

    func exists(_ path: String) -> Bool {
        guard let file = try? url(path) else { return false }
        return isFile(file)
    }

    func read(_ path: String) throws -> Data {
        let file = try url(path)
        guard isFile(file) else { throw problem("missing", "В библиотеке нет файла «\(path)».") }
        let data = try Data(contentsOf: file, options: .mappedIfSafe)
        guard data.count <= LibraryStore.maxBytes else { throw problem("size", "Файл больше 64 МБ: откройте его из Finder.") }
        return data
    }

    func write(_ path: String, _ data: Data) throws {
        guard LibraryStore.writable.contains(where: { path.hasPrefix($0) }) else { throw problem("path", "В эту папку библиотеки программа не записывает.") }
        guard data.count <= LibraryStore.maxBytes else { throw problem("size", "Файл слишком велик.") }
        let file = try url(path)
        try manager.createDirectory(at: file.deletingLastPathComponent(), withIntermediateDirectories: true)
        try data.write(to: file, options: .atomic)
    }

    func remove(_ path: String) throws {
        guard let area = LibraryStore.writable.first(where: { path.hasPrefix($0) }), area != "output/" else { throw problem("path", "Из этой папки библиотеки программа ничего не удаляет.") }
        let file = try url(path)
        if isFile(file) { try manager.removeItem(at: file) }
    }

    // What a folder of the library holds; the root itself when nothing is named.
    func list(_ directory: String) throws -> [[String: Any]] {
        let folder = directory.isEmpty ? root : try url(directory)
        var isDirectory: ObjCBool = false
        guard manager.fileExists(atPath: folder.path, isDirectory: &isDirectory), isDirectory.boolValue else { throw problem("missing", "В библиотеке нет папки «\(directory)».") }
        let entries = try manager.contentsOfDirectory(atPath: folder.path).filter { !$0.hasPrefix(".") }.sorted { $0.localizedLowercase < $1.localizedLowercase }
        return entries.map { name in
            let file = folder.appendingPathComponent(name)
            var folderFlag: ObjCBool = false
            manager.fileExists(atPath: file.path, isDirectory: &folderFlag)
            let attributes = folderFlag.boolValue ? nil : try? manager.attributesOfItem(atPath: file.path)
            return ["name": name, "path": directory.isEmpty ? name : directory + "/" + name, "directory": folderFlag.boolValue, "bytes": (attributes?[.size] as? NSNumber)?.intValue ?? 0]
        }
    }

    // The starter library goes in once, file by file; what is already there stays as it is.
    func seed(from source: URL?) throws -> [String] {
        guard let source else { return [] }
        var created: [String] = []
        let entries = (try? manager.contentsOfDirectory(atPath: source.path)) ?? []
        for name in entries.sorted() where !name.hasPrefix(".") {
            var isDirectory: ObjCBool = false
            manager.fileExists(atPath: source.appendingPathComponent(name).path, isDirectory: &isDirectory)
            var children = [name]
            if isDirectory.boolValue { children = ((try? manager.subpathsOfDirectory(atPath: source.appendingPathComponent(name).path)) ?? []).map { name + "/" + $0 } }
            for child in children.sorted() {
                var directory: ObjCBool = false
                manager.fileExists(atPath: source.appendingPathComponent(child).path, isDirectory: &directory)
                guard !directory.boolValue, !child.split(separator: "/").contains(where: { $0.hasPrefix(".") }), let target = try? url(child) else { continue }
                if !isFile(target) {
                    try manager.createDirectory(at: target.deletingLastPathComponent(), withIntermediateDirectories: true)
                    try manager.copyItem(at: source.appendingPathComponent(child), to: target)
                    created.append(child)
                }
            }
        }
        return created
    }

    // A ZIP copy of the library, made before anything compares it with GitHub or writes over it.
    @discardableResult
    func backup(including output: Bool = false) throws -> URL {
        let names = LibraryStore.folders.filter { output || $0 != "output" }.filter { manager.fileExists(atPath: root.appendingPathComponent($0).path) }
        guard !names.isEmpty else { throw problem("empty", "В библиотеке пока нечего сохранять.") }
        var target = root.appendingPathComponent("backups/LicenseBuilder-\(stamp()).zip")
        var attempt = 2  // two copies within a second do not melt into one archive
        while isFile(target) {
            target = root.appendingPathComponent("backups/LicenseBuilder-\(stamp())-\(attempt).zip")
            attempt += 1
        }
        try manager.createDirectory(at: target.deletingLastPathComponent(), withIntermediateDirectories: true)
        let process = Process()
        process.executableURL = URL(fileURLWithPath: "/usr/bin/zip")
        process.currentDirectoryURL = root
        process.arguments = ["-q", "-r", target.path] + names
        try process.run()
        process.waitUntilExit()
        guard process.terminationStatus == 0, isFile(target) else { throw problem("backup", "Не удалось создать резервную копию библиотеки.") }
        return target
    }

    // Built documents go to their own folder; a build is never written over another one.
    func writeOutput(folder: String, files: [(name: String, data: Data)]) throws -> [URL] {
        guard LibraryStore.isPlain(folder), !folder.contains("/"), (1...20).contains(files.count) else { throw problem("name", "Недопустимое имя папки для документов.") }
        for file in files where !LibraryStore.isPlain(file.name) || file.name.contains("/") || file.data.count > LibraryStore.maxBytes {
            throw problem("name", "Недопустимое имя файла: \(file.name)")
        }
        let directory = root.appendingPathComponent("output").appendingPathComponent(folder)
        try manager.createDirectory(at: directory, withIntermediateDirectories: true)
        return try files.map { file in
            let url = directory.appendingPathComponent(file.name)
            if isFile(url) {
                // The same document once again is not another build: the folder stays as it is.
                if (try? Data(contentsOf: url)) == file.data { return url }
                try manager.moveItem(at: url, to: movedAside(url))
            }
            try file.data.write(to: url, options: .atomic)
            return url
        }
    }

    // An earlier build of the same name is kept beside the new one.
    private func movedAside(_ url: URL, attempt: Int = 2) -> URL {
        let stem = url.deletingPathExtension().lastPathComponent, extensionName = url.pathExtension
        let candidate = url.deletingLastPathComponent().appendingPathComponent("\(stem) (предыдущая версия \(attempt)).\(extensionName)")
        return isFile(candidate) ? movedAside(url, attempt: attempt + 1) : candidate
    }
}
