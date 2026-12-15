import AppKit
import ServiceManagement

// The helper as it shows itself: an item in the menu bar and one window with what is running,
// where the library is and how Word is connected. The server keeps running when the window is closed.
final class HelperApp: NSObject, NSApplicationDelegate, NSWindowDelegate {
    static let port = LocalServer.defaultPort
    static let libraryKey = "libraryRoot"
    static let minimumDays = 30

    private(set) var library: LibraryStore?
    private(set) var server: LocalServer?
    private var window: NSWindow?
    private var item: NSStatusItem?
    private var api: Api?
    private let notes = NSTextField(wrappingLabelWithString: "")
    private let login = NSButton(checkboxWithTitle: "Запускать помощник при входе в систему", target: nil, action: nil)

    var resources: URL { Bundle.main.resourceURL ?? URL(fileURLWithPath: CommandLine.arguments[0]).deletingLastPathComponent() }
    var web: URL { resources.appendingPathComponent("web") }
    var seed: URL? { let url = resources.appendingPathComponent("seed"); return FileManager.default.fileExists(atPath: url.path) ? url : nil }
    var manifest: URL? { let url = resources.appendingPathComponent("manifest.xml"); return FileManager.default.fileExists(atPath: url.path) ? url : nil }
    var libraryRoot: URL { UserDefaults.standard.string(forKey: HelperApp.libraryKey).map { URL(fileURLWithPath: $0) } ?? LibraryStore.standard }

    func applicationDidFinishLaunching(_ notification: Notification) {
        notes.maximumNumberOfLines = 14
        notes.isSelectable = true
        login.target = self
        login.action = #selector(toggleLogin)
        installStatusItem()
        do { try start() } catch { show(String(describing: error)) }
        openWindow()
    }

    // Serves the panel, and makes sure Word knows the add-in.
    func start() throws {
        try LocalIdentity.prepare()
        try openLibrary()
        try serve()
        refresh()
        // Word is told of the add-in once the panel can be served: macOS asks the user before
        // another program's folder is touched, and that answer may take its time.
        DispatchQueue.global().async { [weak self] in
            guard let self, let manifest = self.manifest else { return }
            do { _ = try WordManifest.install(from: manifest) }
            catch { DispatchQueue.main.async { self.show("Надстройка для Word не установлена: \(error)\nНажмите «Подключить Word».") } }
            DispatchQueue.main.async { self.refresh() }
        }
    }

    private func serve() throws {
        server?.stop()
        let api = Api(library: library!, port: HelperApp.port, manifest: manifest)
        let server = LocalServer(port: HelperApp.port, web: web, identity: try LocalIdentity.load(), log: { message in
            guard message.hasPrefix("ERROR") else { return }
            DispatchQueue.main.async { [weak self] in self?.show(String(message.dropFirst(6))) }
        }, api: { [weak api] request in api?.call(request) ?? .refused(500, "Помощник ещё не готов.") })
        try server.start()
        self.api = api
        self.server = server
    }

    private func restart() {
        do { try serve() } catch { server = nil; show(String(describing: error)) }
    }

    // Opens the library and puts the starter set in where nothing lies yet.
    private func openLibrary() throws {
        library = try LibraryStore(root: libraryRoot)
        if let library, let seed { _ = try library.seed(from: seed) }
    }

    // ---- what the buttons do ---------------------------------------------------------------
    func connectWord() -> String {
        do {
            var lines: [String] = []
            if !LocalIdentity.isTrusted() { try LocalIdentity.trust(); lines.append("macOS доверяет локальному сертификату.") }
            if let manifest { lines.append(try WordManifest.install(from: manifest) ? "Надстройка License Builder установлена для Word." : "Надстройка License Builder уже установлена.") }
            lines.append("Открытый Word перезапустите. Панель открывается кнопкой «License Builder» на ленте или через «Вставка → Надстройки → Мои надстройки».")
            return lines.joined(separator: "\n")
        } catch { return String(describing: error) }
    }

    func renewCertificate() -> String {
        do {
            let info = try LocalIdentity.renew()
            restart()
            return "Новый сертификат действует до \(dayString(info.expires))."
        } catch { return String(describing: error) }
    }

    func backup() -> String {
        do {
            guard let library else { throw problem("library", "Библиотека не открыта.") }
            let archive = try library.backup(including: true)
            NSWorkspace.shared.activateFileViewerSelecting([archive])
            return "Резервная копия: \(archive.path)"
        } catch { return String(describing: error) }
    }

    func chooseLibrary() -> String {
        let panel = NSOpenPanel()
        panel.canChooseFiles = false
        panel.canChooseDirectories = true
        panel.canCreateDirectories = true
        panel.prompt = "Выбрать"
        panel.message = "Папка библиотеки License Builder"
        guard panel.runModal() == .OK, let url = panel.url else { return "Папка не изменена." }
        UserDefaults.standard.set(url.path, forKey: HelperApp.libraryKey)
        do { try openLibrary(); restart(); return "Библиотека: \(url.path)" } catch { return String(describing: error) }
    }

    @objc private func toggleLogin() { show(setLoginItem(login.state == .on)) }

    func setLoginItem(_ on: Bool) -> String {
        guard #available(macOS 13.0, *) else { return "Автозапуск настраивается вручную: Системные настройки → Основные → Объекты входа." }
        do {
            if on { try SMAppService.mainApp.register() } else { try SMAppService.mainApp.unregister() }
            return on ? "Помощник будет запускаться при входе в систему." : "Помощник больше не запускается при входе в систему."
        } catch { return "Не удалось изменить автозапуск: \(error.localizedDescription)" }
    }

    var launchesAtLogin: Bool {
        guard #available(macOS 13.0, *) else { return false }
        return SMAppService.mainApp.status == .enabled
    }

    // ---- what the window shows ---------------------------------------------------------------
    func summary() -> String {
        var lines = [server == nil ? "Сервер не запущен." : "Сервер работает: https://localhost:\(HelperApp.port). Панель открывается из Word."]
        if let library {
            let blocks = ((try? library.list("rights")) ?? []).filter { text($0, "name").hasSuffix(".docx") }.count
            lines.append("Библиотека: \(library.root.path) — \(blocks) блоков прав, шаблонов: \(Api.roles.filter { library.exists("templates/\($0).docx") }.joined(separator: ", "))")
        } else { lines.append("Библиотека не открыта: \(libraryRoot.path)") }
        if let info = try? LocalIdentity.info() {
            let days = Int((info.expires.timeIntervalSinceNow / 86400).rounded(.down))
            var line = "Сертификат действует до \(dayString(info.expires))"
            if days < HelperApp.minimumDays { line += " — скоро обновите его" }
            line += LocalIdentity.isTrusted() ? "." : "; macOS ему пока не доверяет — нажмите «Подключить Word»."
            lines.append(line + " Осталось дней: \(max(days, 0)).")
        } else { lines.append("Локальный сертификат не создан: нажмите «Подключить Word».") }
        let installed = FileManager.default.fileExists(atPath: WordManifest.target.path)
        lines.append("Надстройка Word: " + (installed ? (manifest.map { WordManifest.isCurrent($0) } ?? true ? "установлена." : "устарела — нажмите «Подключить Word» и перезапустите Word.") : "не установлена — нажмите «Подключить Word»."))
        return lines.joined(separator: "\n")
    }

    private func refresh() {
        notes.stringValue = summary()
        login.state = launchesAtLogin ? .on : .off
    }

    private func show(_ message: String) {
        notes.stringValue = message + "\n\n" + summary()
    }

    // ---- the window and the menu bar item ----------------------------------------------------
    private func openWindow() {
        let frame = NSRect(x: 0, y: 0, width: 620, height: 560)
        let window = NSWindow(contentRect: frame, styleMask: [.titled, .closable], backing: .buffered, defer: false)
        window.title = "License Builder — локальный помощник"
        window.delegate = self
        window.isReleasedWhenClosed = false
        let heading = NSTextField(labelWithString: "License Builder работает на этом Mac")
        heading.font = .boldSystemFont(ofSize: 18)
        let intro = NSTextField(wrappingLabelWithString: "Панель открывается внутри Word и общается только с этим помощником. Шаблоны, база прав и настройки лежат в папке библиотеки на этом компьютере; в интернет ничего не уходит без нажатия «Синхронизировать».")
        let stack = NSStackView(views: [
            heading, intro,
            row(button("Подключить Word", #selector(connect)), button("Обновить сертификат", #selector(renew))),
            row(button("Показать библиотеку", #selector(reveal)), button("Другая папка…", #selector(choose))),
            row(button("Резервная копия", #selector(saveCopy)), login),
            notes,
        ])
        stack.orientation = .vertical
        stack.spacing = 14
        stack.alignment = .leading
        stack.translatesAutoresizingMaskIntoConstraints = false
        window.contentView!.addSubview(stack)
        NSLayoutConstraint.activate([
            stack.leadingAnchor.constraint(equalTo: window.contentView!.leadingAnchor, constant: 24),
            stack.trailingAnchor.constraint(equalTo: window.contentView!.trailingAnchor, constant: -24),
            stack.topAnchor.constraint(equalTo: window.contentView!.topAnchor, constant: 24),
            stack.bottomAnchor.constraint(lessThanOrEqualTo: window.contentView!.bottomAnchor, constant: -24),
            intro.widthAnchor.constraint(equalTo: stack.widthAnchor), notes.widthAnchor.constraint(equalTo: stack.widthAnchor),
        ])
        window.center()
        window.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
        self.window = window
        refresh()
    }

    private func row(_ views: NSView...) -> NSView {
        let stack = NSStackView(views: views)
        stack.orientation = .horizontal
        stack.spacing = 10
        stack.alignment = .centerY
        return stack
    }

    private func button(_ title: String, _ action: Selector) -> NSButton {
        let button = NSButton(title: title, target: self, action: action)
        button.bezelStyle = .rounded
        return button
    }

    private func installStatusItem() {
        item = NSStatusBar.system.statusItem(withLength: NSStatusItem.squareLength)
        item?.button?.title = "LB"
        let menu = NSMenu()
        for (title, action) in [("Настройки License Builder", #selector(settings)), ("Показать библиотеку", #selector(reveal)), ("Выход", #selector(quit))] {
            let entry = NSMenuItem(title: title, action: action, keyEquivalent: "")
            entry.target = self
            menu.addItem(entry)
            if title == "Показать библиотеку" { menu.addItem(.separator()) }
        }
        item?.menu = menu
    }

    @objc private func settings() { window?.makeKeyAndOrderFront(nil); NSApp.activate(ignoringOtherApps: true); refresh() }
    @objc private func connect() { show(connectWord()) }
    @objc private func renew() { show(renewCertificate()) }
    @objc private func saveCopy() { show(backup()) }
    @objc private func choose() { show(chooseLibrary()) }
    @objc private func reveal() { NSWorkspace.shared.activateFileViewerSelecting([library?.root ?? libraryRoot]) }
    @objc private func quit() { server?.stop(); NSApp.terminate(nil) }
}
