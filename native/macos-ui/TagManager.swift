import AppKit

struct TagMark {
    let id: String, kind: String, ref: String, title: String, preview: String
}
struct TagSnapshot {
    var document = "", selection = "", message = "", acknowledgement = ""
    var marks: [TagMark] = []
    init(_ input: String) throws {
        let lines = input.components(separatedBy: "\n")
        guard lines.first == "LBT1", input.utf8.count < 12_000_000 else { throw BridgeError("Некорректный список меток") }
        var seen = Set<String>(), headers = Set<String>()
        for line in lines.dropFirst() where !line.isEmpty {
            let p = line.components(separatedBy: "\t")
            if ["D", "S", "E", "A"].contains(p[0]) {
                guard p.count == 2, headers.insert(p[0]).inserted else { throw BridgeError("Повтор заголовка") }
                if p[0] == "A" { guard identifier(p[1]) else { throw BridgeError("Неверный ответ команды") }; acknowledgement = p[1]; continue }
                let value = try unpack(p[1])
                if p[0] == "D" { document = value }; if p[0] == "S" { selection = value }; if p[0] == "E" { message = value }
            } else {
                guard p.count == 6, p[0] == "R", identifier(p[1]), identifier(p[3]), ["f", "b", "z"].contains(p[2]), seen.insert(p[1]).inserted else { throw BridgeError("Повреждено назначение") }
                marks.append(TagMark(id:p[1], kind:p[2], ref:p[3], title:try unpack(p[4]), preview:try unpack(p[5])))
            }
        }
        guard headers.subtracting(["A"]) == Set(["D", "S", "E"]) else { throw BridgeError("Неполный список меток") }
    }
    func groups(kind: String, query: String) -> [[TagMark]] {
        var groups: [[TagMark]] = []
        for mark in marks where mark.kind == kind {
            if let at = groups.firstIndex(where: { $0[0].ref == mark.ref }) { groups[at].append(mark) } else { groups.append([mark]) }
        }
        return groups.filter { query.isEmpty || $0[0].title.localizedCaseInsensitiveContains(query) }
    }
}

final class TagManager: NSObject, NSApplicationDelegate, NSWindowDelegate, NSTableViewDataSource, NSTableViewDelegate, NSSearchFieldDelegate {
    let folder: URL
    var snapshot: TagSnapshot
    var window: NSWindow!
    var timer: Timer?
    var signature = ""
    var rows: [[TagMark]] = []
    var reloading = false
    var busy = false
    var presentWindow = true
    let table = NSTableView()
    let name = NSTextField()
    let search = NSSearchField()
    let document = NSTextField(labelWithString: "")
    let selectedText = NSTextField(wrappingLabelWithString: "")
    let status = NSTextField(wrappingLabelWithString: "")
    let tabs = NSSegmentedControl(labels:["Поля", "Блоки прав", "Место вставки"], trackingMode:.selectOne, target:nil, action:nil)
    let places = NSPopUpButton()
    var buttons: [NSButton] = []
    init(folder: URL) throws {
        self.folder = folder
        snapshot = try TagSnapshot(String(contentsOf:folder.appendingPathComponent("snapshot"), encoding:.utf8))
    }
    func stack(_ views:[NSView], horizontal:Bool = false) -> NSStackView {
        let s = NSStackView(views:views); s.orientation = horizontal ? .horizontal : .vertical; s.spacing = 10; s.alignment = horizontal ? .centerY : .leading
        return s
    }
    func button(_ title:String, _ command:String) -> NSButton {
        let b = NSButton(title:title, target:self, action:#selector(act(_:))); b.identifier = NSUserInterfaceItemIdentifier(command); b.bezelStyle = .rounded; buttons.append(b); return b
    }
    func applicationDidFinishLaunching(_ notification:Notification) {
        window = NSWindow(contentRect:NSRect(x:0,y:0,width:600,height:490),styleMask:[.titled,.closable,.resizable],backing:.buffered,defer:false)
        window.backgroundColor = .windowBackgroundColor
        window.title = "Метки шаблона"; window.delegate = self; window.isReleasedWhenClosed = false
        window.contentMinSize = NSSize(width:550,height:460); if presentWindow { window.setFrameAutosaveName("LicenseBuilderTags") }
        tabs.selectedSegment = 0; tabs.target = self; tabs.action = #selector(section)
        search.placeholderString = "Найти метку"; search.delegate = self
        name.placeholderString = "Название нового поля"; name.font = .systemFont(ofSize:14)
        document.font = .systemFont(ofSize:12); document.textColor = .secondaryLabelColor; document.lineBreakMode = .byTruncatingMiddle
        selectedText.font = .systemFont(ofSize:12); selectedText.maximumNumberOfLines = 2
        status.font = .systemFont(ofSize:12); status.maximumNumberOfLines = 2
        let col = NSTableColumn(identifier:NSUserInterfaceItemIdentifier("tag")); col.title = "Назначения"; table.addTableColumn(col)
        table.headerView = nil; table.rowHeight = 43; table.delegate = self; table.dataSource = self; table.usesAlternatingRowBackgroundColors = true
        let scroll = NSScrollView(); scroll.documentView = table; scroll.hasVerticalScroller = true; scroll.borderType = .bezelBorder
        places.setContentCompressionResistancePriority(.defaultLow,for:.horizontal)
        places.target = self; places.action = #selector(placeChanged)
        let create = button("Добавить", "field"); create.keyEquivalent = "\r"
        let addRow = stack([name,create],horizontal:true)
        let actions = stack([button("Связать с выделением", "link"),button("Переименовать", "rename")],horizontal:true)
        let locations = stack([places,button("Показать в Word", "goto"),button("Убрать метку", "remove")],horizontal:true)
        let footer = stack([button("Обновить выделение", "refresh"),button("Закрыть", "close")],horizontal:true)
        let body = stack([document,tabs,selectedText,addRow,search,scroll,actions,locations,status,footer])
        body.translatesAutoresizingMaskIntoConstraints = false; window.contentView!.addSubview(body)
        NSLayoutConstraint.activate([body.leadingAnchor.constraint(equalTo:window.contentView!.leadingAnchor,constant:20),body.trailingAnchor.constraint(equalTo:window.contentView!.trailingAnchor,constant:-20),body.topAnchor.constraint(equalTo:window.contentView!.topAnchor,constant:16),body.bottomAnchor.constraint(equalTo:window.contentView!.bottomAnchor,constant:-16),locations.widthAnchor.constraint(equalTo:body.widthAnchor),places.widthAnchor.constraint(greaterThanOrEqualToConstant:90),scroll.heightAnchor.constraint(greaterThanOrEqualToConstant:95),scroll.widthAnchor.constraint(equalTo:body.widthAnchor),name.widthAnchor.constraint(greaterThanOrEqualToConstant:320),search.widthAnchor.constraint(equalTo:body.widthAnchor),tabs.widthAnchor.constraint(equalTo:body.widthAnchor),document.widthAnchor.constraint(equalTo:body.widthAnchor),selectedText.widthAnchor.constraint(equalTo:body.widthAnchor),status.widthAnchor.constraint(equalTo:body.widthAnchor)])
        if !presentWindow || !window.setFrameUsingName("LicenseBuilderTags") { window.center() }
        if let screen = window.screen ?? NSScreen.main { window.setFrame(window.constrainFrameRect(window.frame,to:screen),display:false) }
        reload(); if presentWindow { window.makeKeyAndOrderFront(nil); NSApp.activate(ignoringOtherApps:true) }
        window.contentView?.layoutSubtreeIfNeeded()
        try? String(ProcessInfo.processInfo.processIdentifier).write(to:folder.appendingPathComponent("alive"),atomically:true,encoding:.utf8)
        timer = Timer.scheduledTimer(withTimeInterval:0.4,repeats:true) { [weak self] _ in self?.tick() }
    }
    var kind:String { ["f","b","z"][max(0,tabs.selectedSegment)] }
    var group:[TagMark] { rows.indices.contains(table.selectedRow) ? rows[table.selectedRow] : [] }
    var mark:TagMark? { group.indices.contains(places.indexOfSelectedItem) ? group[places.indexOfSelectedItem] : group.first }
    @objc func section() { search.stringValue = ""; name.stringValue = ""; reload() }
    func controlTextDidChange(_ obj:Notification) { reload() }
    func numberOfRows(in tableView:NSTableView) -> Int { rows.count }
    func tableView(_ tableView:NSTableView, viewFor tableColumn:NSTableColumn?, row:Int) -> NSView? {
        let g = rows[row]
        if g[0].id.hasPrefix("C_") { return NSTextField(wrappingLabelWithString:g[0].title + " · из комплекта\n" + g[0].preview) }
        let label = NSTextField(wrappingLabelWithString:g[0].title + " · " + String(g.count) + (g.count == 1 ? " место\n" : g.count < 5 ? " места\n" : " мест\n") + g[0].preview)
        label.font = .systemFont(ofSize:13); label.maximumNumberOfLines = 2; return label
    }
    func tableViewSelectionDidChange(_ notification:Notification) { updatePlaces(); if !reloading, let m = mark { name.stringValue = m.title } }
    func updatePlaces() {
        places.removeAllItems(); for (i,m) in group.enumerated() { places.addItem(withTitle:"Место \(i+1): " + String(m.preview.prefix(24))) }
        updateButtons()
    }
    @objc func placeChanged() { updateButtons() }
    func updateButtons() {
        for b in buttons {
            let a = b.identifier!.rawValue
            b.isEnabled = !busy && (!(mark?.id.hasPrefix("C_") ?? false) || !["rename","goto","remove"].contains(a)) && (!["link","rename","goto","remove"].contains(a) || mark != nil)
            if a == "link" { b.isHidden = kind != "f" }
            if a == "rename" { b.isHidden = kind == "z" }
            if a == "field" { b.title = kind == "z" ? "Отметить место" : "Добавить" }
        }
        name.isHidden = kind == "z"; name.placeholderString = kind == "f" ? "Название поля" : "Название блока прав"
    }
    func reload() {
        reloading = true; defer { reloading = false }
        let ref = mark?.ref
        rows = snapshot.groups(kind:kind,query:search.stringValue)
        table.reloadData(); if let at = rows.firstIndex(where:{$0[0].ref == ref}) { table.selectRowIndexes(IndexSet(integer:at),byExtendingSelection:false) }
        document.stringValue = URL(fileURLWithPath:snapshot.document).lastPathComponent
        document.toolTip = snapshot.document
        selectedText.stringValue = snapshot.selection.trimmingCharacters(in:.whitespacesAndNewlines).isEmpty ? "Выделите текст в Word, затем добавьте поле или свяжите с существующим." : "Выделение при последнем обновлении: «" + snapshot.selection + "»"
        status.stringValue = snapshot.message.isEmpty ? (rows.isEmpty ? "Назначений пока нет. Выделите фрагмент в документе и добавьте первое." : "Связывайте повторения с полем. «Убрать метку» сохраняет текст.") : snapshot.message
        status.textColor = snapshot.message.isEmpty ? .secondaryLabelColor : .systemRed
        updatePlaces()
    }
    func tick() {
        let fm = FileManager.default
        if fm.fileExists(atPath:folder.appendingPathComponent("focus").path) { try? fm.removeItem(at:folder.appendingPathComponent("focus")); window.makeKeyAndOrderFront(nil); NSApp.activate(ignoringOtherApps:true) }
    }
    @objc func act(_ sender:NSButton) {
        let command = sender.identifier!.rawValue
        if command == "close" { window.close(); return }
        var action = command
        if action == "field" { action = kind == "z" ? "zone" : kind == "b" ? "block" : "field" }
        do {
            if ["field","block","rename"].contains(action) && name.stringValue.trimmingCharacters(in:.whitespacesAndNewlines).isEmpty { throw BridgeError("Введите название.") }
            let nonce = try String(contentsOf:folder.appendingPathComponent("nonce"),encoding:.utf8)
            guard identifier(nonce), ["field","block","zone","link","rename","goto","remove","refresh"].contains(action) else { throw BridgeError("Сеанс повреждён") }
            busy = true; updateButtons(); defer { busy = false; updateButtons() }
            let commandID = UUID().uuidString
            let request = nonce + "\t" + action + "\t" + (mark?.id ?? "") + "\t" + pack(name.stringValue) + "\t" + commandID
            try request.write(to:folder.appendingPathComponent("command"),atomically:true,encoding:.utf8)
            var error:NSDictionary?
            let script = NSAppleScript(source:"tell application \"Microsoft Word\" to run VB macro macro name \"STFLicenseBuilder.STFTagManager.STF_TagCallback\"")!
            script.executeAndReturnError(&error)
            if let e = error { throw BridgeError("Word не выполнил команду. Разрешите автоматизацию Word и проверьте макросы. " + String(describing:e[NSAppleScript.errorMessage] ?? "")) }
            let response = try TagSnapshot(String(contentsOf:folder.appendingPathComponent("snapshot"),encoding:.utf8))
            guard response.acknowledgement == commandID else { throw BridgeError("Word не подтвердил команду. Проверьте макросы и откройте менеджер заново.") }
            snapshot = response; reload()
            if snapshot.message.isEmpty && ["field","block"].contains(action) {
                if let at = rows.firstIndex(where:{$0[0].title == name.stringValue.trimmingCharacters(in:.whitespacesAndNewlines)}) {
                    table.selectRowIndexes(IndexSet(integer:at),byExtendingSelection:false); table.scrollRowToVisible(at)
                }
                name.stringValue = ""
            }
            if action != "goto" { window.makeKeyAndOrderFront(nil); NSApp.activate(ignoringOtherApps:true) }
        } catch { status.stringValue = String(describing:error); status.textColor = .systemRed }
    }
    func windowWillClose(_ notification:Notification) {
        timer?.invalidate()
        let known = Set(["nonce","snapshot","command","alive","focus"])
        if let files = try? FileManager.default.contentsOfDirectory(atPath:folder.path), Set(files).isSubset(of:known) {
            try? FileManager.default.removeItem(at:folder)
        }
        NSApp.terminate(nil)
    }
}
