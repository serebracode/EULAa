import AppKit
import Darwin

final class NativeEditor: NSObject, NSApplicationDelegate, NSWindowDelegate, NSTableViewDataSource, NSTableViewDelegate {
    var model: NativeCard
    let responseURL: URL
    var window: NSWindow!
    let body = NSView()
    let status = NSTextField(wrappingLabelWithString: "")
    var inputs: [String: NSTextField] = [:]
    var textAreas: [String: NSTextView] = [:]
    var currency: NSPopUpButton?
    var choices: [String: NSButton] = [:]
    var table: NSTableView?
    var completed = false
    var presentWindow = true
    let build = NSButton(title: "Собрать DOCX", target: nil, action: nil)
    var nav: NSSegmentedControl!
    init(model: NativeCard, responseURL: URL) { self.model = model; self.responseURL = responseURL }
    func applicationDidFinishLaunching(_ notification: Notification) {
        window = NSWindow(contentRect: NSRect(x: 0, y: 0, width: 720, height: 520), styleMask: [.titled, .closable, .resizable], backing: .buffered, defer: false)
        window.title = "License Builder"; window.delegate = self; window.isReleasedWhenClosed = false
        window.contentMinSize = NSSize(width: 600, height: 280)
        let root = NSView(); window.contentView = root
        nav = NSSegmentedControl(labels: model.visual ? ["Права", "Данные"] : ["Права", "Документ", "Лицензиат", "Лицензиар"], trackingMode: .selectOne, target: self, action: #selector(changeSection(_:)))
        nav.segmentDistribution = .fillEqually; nav.selectedSegment = model.view < (model.visual ? 2 : 4) ? model.view : -1
        let close = button("Закрыть", "close"); close.keyEquivalent = "\u{1b}"
        build.target = self; build.action = #selector(buildDocument); build.bezelStyle = .rounded; build.keyEquivalent = "\r"
        let spacer = NSView(); spacer.setContentHuggingPriority(.init(1), for: .horizontal)
        let footer = stack([close, button("Новая", "new"), button("База", "library"), button("Синхронизация", "sync"), spacer, build], horizontal: true)
        footer.alignment = .centerY
        status.font = .systemFont(ofSize: NSFont.smallSystemFontSize); status.textColor = .secondaryLabelColor; status.maximumNumberOfLines = 2
        for view in [nav!, body, status, footer] { view.translatesAutoresizingMaskIntoConstraints = false; root.addSubview(view) }
        NSLayoutConstraint.activate([
            nav.topAnchor.constraint(equalTo: root.topAnchor, constant: 20), nav.centerXAnchor.constraint(equalTo: root.centerXAnchor), nav.widthAnchor.constraint(equalToConstant: 460),
            body.topAnchor.constraint(equalTo: nav.bottomAnchor, constant: 20), body.leadingAnchor.constraint(equalTo: root.leadingAnchor, constant: 24), body.trailingAnchor.constraint(equalTo: root.trailingAnchor, constant: -24),
            body.bottomAnchor.constraint(equalTo: status.topAnchor, constant: -12), status.leadingAnchor.constraint(equalTo: body.leadingAnchor), status.trailingAnchor.constraint(equalTo: body.trailingAnchor),
            status.bottomAnchor.constraint(equalTo: footer.topAnchor, constant: -12), footer.leadingAnchor.constraint(equalTo: body.leadingAnchor), footer.trailingAnchor.constraint(equalTo: body.trailingAnchor), footer.bottomAnchor.constraint(equalTo: root.bottomAnchor, constant: -20)
        ])
        draw()
        window.center()
        if let screen = NSScreen.main { window.setFrame(window.constrainFrameRect(window.frame, to: screen), display: false) }
        if presentWindow { window.makeKeyAndOrderFront(nil); NSApp.activate(ignoringOtherApps: true) }
        window.contentView?.layoutSubtreeIfNeeded()
    }
    func label(_ text: String, bold: Bool = false) -> NSTextField {
        let field = NSTextField(wrappingLabelWithString: text)
        field.font = bold ? .boldSystemFont(ofSize: NSFont.systemFontSize) : .systemFont(ofSize: NSFont.systemFontSize)
        return field
    }
    func stack(_ views: [NSView], horizontal: Bool = false) -> NSStackView {
        let result = NSStackView(views: views); result.orientation = horizontal ? .horizontal : .vertical
        result.alignment = horizontal ? .top : .leading; result.spacing = horizontal ? 12 : 12
        return result
    }
    func button(_ title: String, _ action: String) -> NSButton {
        let result = NSButton(title: title, target: self, action: #selector(command(_:)))
        result.identifier = NSUserInterfaceItemIdentifier(action); result.bezelStyle = .rounded
        return result
    }
    func mount(_ view: NSView) {
        view.translatesAutoresizingMaskIntoConstraints = false; body.addSubview(view)
        NSLayoutConstraint.activate([view.leadingAnchor.constraint(equalTo: body.leadingAnchor), view.trailingAnchor.constraint(equalTo: body.trailingAnchor), view.topAnchor.constraint(equalTo: body.topAnchor), view.bottomAnchor.constraint(equalTo: body.bottomAnchor)])
    }
    func scroll(_ content: NSView) -> NSScrollView {
        let scroll = NSScrollView(); scroll.drawsBackground = false; scroll.hasVerticalScroller = true; scroll.autohidesScrollers = true
        let doc = FlippedView(); scroll.documentView = doc; doc.translatesAutoresizingMaskIntoConstraints = false
        content.translatesAutoresizingMaskIntoConstraints = false; doc.addSubview(content)
        NSLayoutConstraint.activate([doc.widthAnchor.constraint(equalTo: scroll.contentView.widthAnchor), content.leadingAnchor.constraint(equalTo: doc.leadingAnchor), content.trailingAnchor.constraint(equalTo: doc.trailingAnchor, constant: -12), content.topAnchor.constraint(equalTo: doc.topAnchor), content.bottomAnchor.constraint(equalTo: doc.bottomAnchor)])
        return scroll
    }
    func saveInputs() {
        for i in model.fields.indices {
            let key = model.fields[i].key
            if let value = inputs[key]?.stringValue { model.fields[i].value = value }
            if let value = textAreas[key]?.string { model.fields[i].value = value.replacingOccurrences(of: "\n", with: "\r") }
            if key == "CURRENCY", let value = currency?.selectedItem?.representedObject as? String { model.fields[i].value = value }
        }
        for i in model.types.indices { if let check = choices[model.types[i].id] { model.types[i].selected = check.state == .on } }
    }
    func draw() {
        body.subviews.forEach { $0.removeFromSuperview() }; inputs.removeAll(); textAreas.removeAll(); choices.removeAll(); currency = nil; table = nil
        status.textColor = model.message.isEmpty ? .secondaryLabelColor : .systemRed
        status.toolTip = model.message.isEmpty ? nil : model.message
        status.stringValue = model.message.isEmpty ? "Данные сохраняются при закрытии, сборке и служебных действиях" : model.message
        build.isEnabled = (model.visual || model.types.contains { $0.active && $0.selected })
        if model.view == 0 { drawRights() }
        else if model.view < 4 { drawFields() }
        else if model.view == 4 { drawLibrary() }
        else { drawSync() }
        fitWindow()
    }
    func fitWindow() {
        var height: CGFloat = 360
        if model.view == 0 { height = max(280, 200 + CGFloat(model.types.filter { $0.active }.count) * 30) }
        else if model.view == 4 { height = 460 }
        else if model.view < 4 {
            var pending = false; height = 168
            for field in model.fields where model.needed.contains(field.key) && section(field.key) == model.view {
                if multiline(field.key) { if pending { height += 56; pending = false }; height += 112 }
                else if pending { height += 56; pending = false } else { pending = true }
            }
            if pending { height += 56 }
        }
        let maximum = min(CGFloat(520), (window.screen ?? NSScreen.main)?.visibleFrame.height.advanced(by: -60) ?? 520)
        height = min(maximum, max(280, height))
        let frame = window.frame
        window.setContentSize(NSSize(width: max(600, window.contentView?.bounds.width ?? 720), height: height))
        window.setFrameOrigin(NSPoint(x: frame.minX, y: frame.maxY - window.frame.height))
        window.setFrame(window.constrainFrameRect(window.frame, to: window.screen ?? NSScreen.main), display: false)
        window.contentView?.layoutSubtreeIfNeeded()
    }
    func drawRights() {
        var views: [NSView] = [label("Права использования", bold: true)]
        for type in model.types where type.active {
            let check = NSButton(checkboxWithTitle: type.title, target: self, action: #selector(choiceChanged))
            check.state = type.selected ? .on : .off; choices[type.id] = check
            views.append(check)
        }
        if choices.isEmpty { views.append(label(model.visual ? "Отметьте блоки текста в документе библиотеки прав." : "Добавьте DOCX с вашим текстом статьи 3.")); views.append(button(model.visual ? "Открыть библиотеку" : "Добавить DOCX…", model.visual ? "visualLibrary" : "import")) }
        mount(scroll(stack(views)))
    }
    func section(_ key: String) -> Int {
        if model.visual { return 1 }
        if key.hasPrefix("LICENSEE") { return 2 }; if key.hasPrefix("LICENSOR") { return 3 }; return 1
    }
    func field(_ field: CardField) -> NSView {
        var title = field.title
        if field.key == "LICENSEE_BASIS" { title = "Основание полномочий (прежний шаблон)" }
        let caption = label(title)
        let result: NSStackView
        if field.key == "CURRENCY" {
            let popup = NSPopUpButton(frame: .zero, pullsDown: false); popup.addItems(withTitles: ["BYN", "RUB"])
            popup.item(at: 0)?.representedObject = "BYN"; popup.item(at: 1)?.representedObject = "RUB"
            if field.value.isEmpty { popup.insertItem(withTitle: "Выберите валюту", at: 0); popup.item(at: 0)?.representedObject = ""; popup.selectItem(at: 0) }
            else {
                if !["BYN", "RUB"].contains(field.value) { popup.addItem(withTitle: field.value); popup.lastItem?.representedObject = field.value }
                popup.selectItem(withTitle: field.value)
            }
             popup.setAccessibilityLabel(title); currency = popup
            result = stack([caption, popup]); popup.widthAnchor.constraint(equalTo: result.widthAnchor).isActive = true
        } else if multiline(field.key) {
            let area = NSTextView(); area.isRichText = false; area.font = .systemFont(ofSize: NSFont.systemFontSize); area.string = field.value.replacingOccurrences(of: "\r", with: "\n")
            area.isVerticallyResizable = true; area.isHorizontallyResizable = false
            area.autoresizingMask = [.width]; area.frame = NSRect(x: 0, y: 0, width: 500, height: 80)
            area.textContainer?.widthTracksTextView = true; area.setAccessibilityLabel(title)
            let scroller = NSScrollView(); scroller.hasVerticalScroller = true; scroller.borderType = .bezelBorder; scroller.documentView = area
            scroller.heightAnchor.constraint(equalToConstant: 80).isActive = true; textAreas[field.key] = area
            result = stack([caption, scroller]); scroller.widthAnchor.constraint(equalTo: result.widthAnchor).isActive = true
        } else {
            let input = NSTextField(string: field.value); input.font = .systemFont(ofSize: NSFont.systemFontSize); input.setAccessibilityLabel(title); inputs[field.key] = input
            result = stack([caption, input]); input.widthAnchor.constraint(equalTo: result.widthAnchor).isActive = true
        }
        result.spacing = 4; caption.widthAnchor.constraint(equalTo: result.widthAnchor).isActive = true; return result
    }
    func multiline(_ key: String) -> Bool { model.fields.first { $0.key == key }?.isMultiline == true || key.contains("REQUISITES") || key == "FONT_FEATURES" || key == "LICENSEE_AUTHORITY" }
    func drawFields() {
        let visible = model.formFields.filter { model.needed.contains($0.key) && section($0.key) == model.view }
        var rows: [NSView] = []; var pending: NSView?
        for value in visible {
            let control = field(value)
            if multiline(value.key) {
                if let first = pending { rows.append(first); pending = nil }; rows.append(control)
            } else if let first = pending {
                let row = stack([first, control], horizontal: true); row.distribution = .fillEqually; first.widthAnchor.constraint(equalTo: control.widthAnchor).isActive = true; rows.append(row); pending = nil
            } else { pending = control }
        }
        if let first = pending { rows.append(first) }
        if rows.isEmpty { rows = [label("Для выбранных прав дополнительные поля не требуются.")] }
        let content = stack(rows)
        for row in rows { row.widthAnchor.constraint(equalTo: content.widthAnchor).isActive = true }
        mount(scroll(content))
    }
    func drawLibrary() {
        let list = NSTableView(); let column = NSTableColumn(identifier: .init("title")); column.title = "Типы статьи 3"; list.addTableColumn(column)
        list.headerView = nil; list.rowHeight = 28; list.dataSource = self; list.delegate = self; list.allowsEmptySelection = true; list.columnAutoresizingStyle = .lastColumnOnlyAutoresizingStyle
        let scroller = NSScrollView(); scroller.documentView = list; scroller.hasVerticalScroller = true; scroller.borderType = .bezelBorder
        let actions = stack(model.visual ? [button("Документ библиотеки", "visualLibrary"), button("Подключить DOCX…", "attachLibrary"), button("Обновить", "refreshLibrary"), button("Открыть блок", "edit")] : [button("Создать", "create"), button("Добавить DOCX…", "import"), button("Открыть", "edit"), button("В архив", "archive"), button("Вернуть", "restore")], horizontal: true)
        let content = stack([label("База типов прав", bold: true), scroller, actions]); content.alignment = .leading
        scroller.widthAnchor.constraint(equalTo: content.widthAnchor).isActive = true; scroller.heightAnchor.constraint(greaterThanOrEqualToConstant: 160).isActive = true
        table = list; mount(content); list.reloadData()
        if model.message.isEmpty { status.stringValue = "Архивирование сохраняет файл типа и ранее собранные договоры" }
    }
    func numberOfRows(in tableView: NSTableView) -> Int { model.types.count }
    func tableView(_ tableView: NSTableView, viewFor tableColumn: NSTableColumn?, row: Int) -> NSView? { label(model.types[row].title + (model.types[row].active ? "" : " (архив)")) }
    func drawSync() {
        let rows: [NSView] = [label("Хранение и синхронизация", bold: true), label("GitHub: " + model.sync),
            stack([button("Синхронизировать", "syncNow"), button("Подключение…", "syncSettings")], horizontal: true),
            stack([button("Токен в Keychain…", "token"), button("Подробности статуса", "syncStatus")], horizontal: true),
            stack([button("Резервная копия ZIP", "backup"), button("Разрешить конфликт…", "conflict")], horizontal: true)]
        mount(scroll(stack(rows))); if model.message.isEmpty { status.stringValue = "Локальная библиотека доступна без сети" }
    }
    @objc func changeSection(_ sender: NSSegmentedControl) { saveInputs(); model.view = sender.selectedSegment; model.message = ""; draw() }
    @objc func choiceChanged() { saveInputs(); build.isEnabled = (model.visual || model.types.contains { $0.active && $0.selected }) }
    @objc func buildDocument() { finish("build") }
    @objc func command(_ sender: NSButton) {
        let action = sender.identifier?.rawValue ?? ""
        if action == "library" || action == "sync" { saveInputs(); model.view = action == "library" ? 4 : 5; nav.selectedSegment = -1; draw(); return }
        if action == "new" {
            let alert = NSAlert(); alert.messageText = "Создать новую лицензию?"; alert.informativeText = "Текущая карточка будет сохранена в резервной копии."; alert.addButton(withTitle: "Создать"); alert.addButton(withTitle: "Отмена")
            if alert.runModal() != .alertFirstButtonReturn { return }
        }
        if ["edit", "archive", "restore"].contains(action) && (table?.selectedRow ?? -1) < 0 { status.stringValue = "Выберите тип прав в списке"; return }
        finish(action)
    }
    func finish(_ action: String) {
        guard !completed else { return }; saveInputs()
        let index = table?.selectedRow ?? -1
        let id = index >= 0 && index < model.types.count ? model.types[index].id : ""
        do {
            try model.response(action: action, selectedID: id).write(to: responseURL, atomically: true, encoding: .utf8)
            try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: responseURL.path)
            completed = true; NSApp.terminate(nil)
        } catch { status.stringValue = "Не удалось передать данные Word: " + error.localizedDescription }
    }
    func windowShouldClose(_ sender: NSWindow) -> Bool { finish("close"); return completed }
    func applicationShouldTerminate(_ sender: NSApplication) -> NSApplication.TerminateReply { if !completed { finish("close"); return .terminateCancel }; return .terminateNow }
}
final class FlippedView: NSView { override var isFlipped: Bool { true } }
umask(0o077)
do {
    let args = CommandLine.arguments
    if args.count == 4 && args[1] == "--tags-check" {
        let app = NSApplication.shared; app.setActivationPolicy(.accessory); app.finishLaunching()
        let editor = try TagManager(folder:URL(fileURLWithPath:args[2])); editor.presentWindow = false
        editor.applicationDidFinishLaunching(Notification(name:NSApplication.didFinishLaunchingNotification))
        guard editor.rows.count == 3, editor.rows[0].count == 2 else { throw BridgeError("Linked fields not grouped") }
        editor.table.selectRowIndexes(IndexSet(integer:0),byExtendingSelection:false)
        editor.updatePlaces()
        guard editor.places.numberOfItems == 2 else { throw BridgeError("Missing occurrences") }
        editor.name.stringValue = "Новое поле"
        editor.search.stringValue = "Клиент"; editor.reload()
        guard editor.rows.count == 1, editor.name.stringValue == "Новое поле" else { throw BridgeError("Search lost draft name") }
        editor.search.stringValue = ""; editor.reload()
        editor.table.selectRowIndexes(IndexSet(integer:2),byExtendingSelection:false); editor.updatePlaces()
        guard editor.buttons.first(where:{$0.identifier?.rawValue == "rename"})?.isEnabled == false, editor.buttons.first(where:{$0.identifier?.rawValue == "link"})?.isEnabled == true else { throw BridgeError("External field permissions mismatch") }
        editor.table.selectRowIndexes(IndexSet(integer:0),byExtendingSelection:false); editor.updatePlaces()
        editor.window.contentView?.layoutSubtreeIfNeeded()
        guard let view = editor.window.contentView?.superview, let bitmap = view.bitmapImageRepForCachingDisplay(in:view.bounds) else { throw BridgeError("No manager layout") }
        view.cacheDisplay(in:view.bounds,to:bitmap)
        try bitmap.representation(using:.png,properties:[:])!.write(to:URL(fileURLWithPath:args[3]))
        editor.tabs.selectedSegment = 1; editor.section()
        guard editor.rows.count == 1, editor.buttons.first(where:{$0.identifier?.rawValue == "link"})?.isHidden == true else { throw BridgeError("Block controls mismatch") }
        editor.tabs.selectedSegment = 2; editor.section()
        guard editor.name.isHidden else { throw BridgeError("Zone asks for a name") }
        editor.window.setContentSize(NSSize(width:550,height:460)); editor.window.contentView?.layoutSubtreeIfNeeded()
        guard let root = editor.window.contentView, let body = root.subviews.first as? NSStackView else { throw BridgeError("Missing manager layout") }
        for child in body.arrangedSubviews where !child.isHidden {
            let rect = child.alignmentRect(forFrame:child.frame)
            guard rect.minY >= -1, rect.maxY <= body.bounds.height + 1, rect.minX >= -1, rect.maxX <= body.bounds.width + 1 else { throw BridgeError("Manager clipped at minimum size: \(child.frame) in \(body.bounds)") }
        }
        editor.timer?.invalidate(); print("AppKit manager: grouped fields, occurrences, search, retained draft and sections PASS"); exit(0)
    }
    if args.count == 3 && args[1] == "--manager" {
        let folder = URL(fileURLWithPath:args[2])
        guard folder.lastPathComponent.hasPrefix("licensebuilder-tags-") else { throw BridgeError("Неверный сеанс менеджера") }
        let app = NSApplication.shared; app.setActivationPolicy(.accessory)
        let delegate = try TagManager(folder:folder); app.delegate = delegate; app.run(); exit(0)
    }
    if args.count == 5 && args[1] == "--render" {
        var model = try NativeCard(String(contentsOfFile: args[2], encoding: .utf8))
        model.view = Int(args[4]) ?? 0
        let app = NSApplication.shared; app.setActivationPolicy(.accessory); app.finishLaunching()
        let editor = NativeEditor(model: model, responseURL: URL(fileURLWithPath: "/dev/null")); editor.presentWindow = false
        editor.applicationDidFinishLaunching(Notification(name: NSApplication.didFinishLaunchingNotification))
        guard let view = editor.window.contentView?.superview, let bitmap = view.bitmapImageRepForCachingDisplay(in: view.bounds) else { throw BridgeError("Не удалось отрисовать собственное окно") }
        view.cacheDisplay(in: view.bounds, to: bitmap)
        guard let data = bitmap.representation(using: .png, properties: [:]) else { throw BridgeError("Не удалось сохранить снимок") }
        try data.write(to: URL(fileURLWithPath: args[3])); exit(0)
    }
    if args.count == 4 && args[1] == "--visual-check" {
        let model = try NativeCard(String(contentsOfFile: args[2], encoding: .utf8))
        guard model.visual else { throw BridgeError("Not a visual template") }
        let app = NSApplication.shared; app.setActivationPolicy(.accessory); app.finishLaunching()
        let editor = NativeEditor(model: model, responseURL: URL(fileURLWithPath: args[3])); editor.presentWindow = false
        editor.model.view = 0; editor.applicationDidFinishLaunching(Notification(name: NSApplication.didFinishLaunchingNotification))
        guard editor.nav.segmentCount == 2, let choice = editor.choices["web"] else { throw BridgeError("Visual navigation mismatch") }
        choice.state = .on; editor.choiceChanged()
        editor.nav.selectedSegment = 1; editor.changeSection(editor.nav)
        guard editor.model.formFields.map({ $0.key }) == ["VF_B", "VF_A", "VF_DOMAIN"], editor.inputs.count == 2, let area = editor.textAreas["VF_DOMAIN"] else { throw BridgeError("Visual schema or automatic multiline mismatch") }
        editor.inputs["VF_A"]?.stringValue = "ООО «Пример»"
        area.string = "example.by\nstore.example.by"
        editor.nav.selectedSegment = 0; editor.changeSection(editor.nav)
        editor.choices["web"]?.state = .off; editor.choiceChanged()
        editor.nav.selectedSegment = 1; editor.changeSection(editor.nav)
        guard editor.textAreas["VF_DOMAIN"] == nil, editor.inputs["VF_A"]?.stringValue == "ООО «Пример»" else { throw BridgeError("Conditional field or retained value mismatch") }
        editor.saveInputs()
        try editor.model.response(action: "close").write(to: URL(fileURLWithPath: args[3]), atomically: true, encoding: .utf8)
        print("Visual schema, linked deduplication, dynamic fields and retained edits PASS"); exit(0)
    }
    if args.count == 4 && args[1] == "--ui-check" {
        let model = try NativeCard(String(contentsOfFile: args[2], encoding: .utf8))
        let app = NSApplication.shared; app.setActivationPolicy(.accessory); app.finishLaunching()
        let editor = NativeEditor(model: model, responseURL: URL(fileURLWithPath: args[3])); editor.presentWindow = false
        editor.model.view = 0; editor.applicationDidFinishLaunching(Notification(name: NSApplication.didFinishLaunchingNotification))
        guard let choice = editor.choices["web"] else { throw BridgeError("UI fixture has no web type") }
        choice.state = .on; editor.choiceChanged()
        editor.nav.selectedSegment = 1; editor.changeSection(editor.nav)
        guard editor.inputs["DOMAIN"] != nil, let number = editor.inputs["NUMBER"] else { throw BridgeError("Required dynamic field missing from native UI") }
        number.stringValue = "UI-CHECK-2026"
        editor.nav.selectedSegment = model.visual ? 0 : 2; editor.changeSection(editor.nav)
        editor.nav.selectedSegment = 1; editor.changeSection(editor.nav)
        guard editor.inputs["NUMBER"]?.stringValue == "UI-CHECK-2026" else { throw BridgeError("Native UI lost edited value") }
        editor.saveInputs()
        try editor.model.response(action: "close").write(to: URL(fileURLWithPath: args[3]), atomically: true, encoding: .utf8)
        print("AppKit selection, dynamic fields and retained edits PASS"); exit(0)
    }
    guard args.count == 3 else { throw BridgeError("Открывайте License Builder кнопкой надстройки Word. Переустановите обновление, если окно не запускается.") }
    let model = try NativeCard(String(contentsOfFile: args[1], encoding: .utf8))
    if args[2] == "--validate" { print(model.response(action: "close")); exit(0) }
    let app = NSApplication.shared; app.setActivationPolicy(.accessory)
    let delegate = NativeEditor(model: model, responseURL: URL(fileURLWithPath: args[2])); app.delegate = delegate; app.run()
} catch {
    if CommandLine.arguments.last == "--validate" || CommandLine.arguments.contains("--ui-check") || CommandLine.arguments.contains("--visual-check") || CommandLine.arguments.contains("--render") || CommandLine.arguments.contains("--tags-check") { fputs(String(describing: error) + "\n", stderr); exit(1) }
    let app = NSApplication.shared; app.setActivationPolicy(.accessory); app.activate(ignoringOtherApps: true)
    let alert = NSAlert(); alert.messageText = "License Builder"; alert.informativeText = String(describing: error); alert.runModal(); exit(1)
}
