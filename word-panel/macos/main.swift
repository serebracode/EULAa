import AppKit
import Darwin

// EULAa Helper: serves the Word panel from this computer over HTTPS and gives it a
// local API. Opening the app shows settings. launchd uses --background to omit the window.
do {
    let arguments = CommandLine.arguments
    var smokeLibrary: URL?
    if arguments.count > 1 {
        switch arguments[1] {
        case "--smoke-app":
            guard arguments.count == 3 else { throw problem("arguments", "Нужна временная библиотека.") }
            let root = URL(fileURLWithPath: arguments[2]).resolvingSymlinksInPath()
            let scratch = root.deletingLastPathComponent()
            let temporary = URL(fileURLWithPath: "/private/tmp").resolvingSymlinksInPath()
            guard scratch.deletingLastPathComponent().path == temporary.path,
                  scratch.lastPathComponent.hasPrefix("lb-word-smoke-"), root.lastPathComponent == "library",
                  FileManager.default.fileExists(atPath: root.appendingPathComponent("state/selftest.json").path)
            else { throw problem("arguments", "Не найдена тестовая библиотека.") }
            smokeLibrary = root
        case "--background":
            break
        case "--install":
            // First installation is silent from the user's point of view: prepare the local
            // certificate, sideload the manifest and register the background agent.
            try LocalIdentity.prepare()
            if !LocalIdentity.isTrusted() { try LocalIdentity.trust() }
            if let resource = Bundle.main.resourceURL {
                let manifest = resource.appendingPathComponent("manifest.xml")
                if FileManager.default.fileExists(atPath: manifest.path) { _ = try WordManifest.install(from: manifest) }
            }
            try HelperApp.setBackground(true)
            exit(0)
        case "--enable-background", "--disable-background":
            try HelperApp.setBackground(arguments[1] == "--enable-background")
            exit(0)
        case "--version":
            print(helperVersion)
            exit(0)
        case "--certificate":
            // Makes sure there is a certificate, without touching the trust settings.
            let folder = arguments.count > 2 ? URL(fileURLWithPath: arguments[2]) : LocalIdentity.folder
            try LocalIdentity.prepare(in: folder)
            print("Certificate ready in " + folder.path)
            exit(0)
        case "--manifest":
            // --manifest <file> [folder of Word add-ins]
            guard arguments.count == 3 || arguments.count == 4 else { throw problem("arguments", "Укажите файл манифеста.") }
            print(try WordManifest.install(from: URL(fileURLWithPath: arguments[2]), in: arguments.count == 4 ? URL(fileURLWithPath: arguments[3]) : WordManifest.folder) ? "installed" : "unchanged")
            exit(0)
        case "--status":
            let info = try LocalIdentity.info()
            let state: [String: Any] = ["version": helperVersion, "subject": info?.subject ?? "", "trusted": LocalIdentity.isTrusted(),
                                        "expires": info.map { ISO8601DateFormatter().string(from: $0.expires) } ?? "", "manifest": WordManifest.target.path,
                                        "installed": FileManager.default.fileExists(atPath: WordManifest.target.path)]
            print(String(data: jsonData(state), encoding: .utf8) ?? "")
            exit(0)
        case "--serve":
            // --serve <web folder> <certificate folder> <library folder> [port [GitHub origin for the tests [starter library]]]
            guard (5...8).contains(arguments.count) else { throw problem("arguments", "Ожидается: --serve web сертификат библиотека [порт]") }
            let port = UInt16(arguments.count > 5 ? arguments[5] : String(LocalServer.defaultPort)) ?? 0
            guard port > 0 else { throw problem("arguments", "Неверный порт.") }
            let library = try LibraryStore(root: URL(fileURLWithPath: arguments[4]))
            if arguments.count > 7 { _ = try library.seed(from: URL(fileURLWithPath: arguments[7])) }
            // For the tests of the helper: records to leave alone, as another build's.
            KeychainStore.untouchable = Set((ProcessInfo.processInfo.environment["LB_TEST_OTHER_BUILD"] ?? "").split(separator: ",").map(String.init))
            let api = Api(library: library, port: port, manifest: nil, apiOrigin: arguments.count > 6 ? arguments[6] : GitHub.origin, opens: false)
            let server = LocalServer(port: port, web: URL(fileURLWithPath: arguments[2]), identity: try LocalIdentity.load(in: URL(fileURLWithPath: arguments[3])),
                                     log: { message in print(message); fflush(stdout) }, api: api.call)
            try server.start()
            signal(SIGTERM) { _ in exit(0) }
            signal(SIGINT) { _ in exit(0) }
            dispatchMain()
        default:
            throw problem("arguments", "Неизвестный параметр \(arguments[1]).")
        }
    }
    let app = NSApplication.shared
    app.setActivationPolicy(.accessory)
    let delegate = HelperApp(background: smokeLibrary != nil || arguments.dropFirst().first == "--background", smokeLibrary: smokeLibrary)
    app.delegate = delegate
    app.run()
} catch {
    fputs(String(describing: error) + "\n", stderr)
    exit(1)
}
