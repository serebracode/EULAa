import AppKit

// Native UI feasibility prototype only. No Word automation or document writes.
final class NativeLicensePanel: NSObject, NSApplicationDelegate, NSWindowDelegate {
    private var window: NSWindow!
    private let sections = ["Права", "Документ", "Лицензиат", "Лицензиар"]
    private var pages: [NSView] = []
    private var current = 0
    private let body = NSView()
    private let status = NSTextField(labelWithString: "Нативный прототип · база Word не подключена")
    private let build = NSButton(title: "Собрать DOCX", target: nil, action: nil)
    private var checks: [NSButton] = []

    func applicationDidFinishLaunching(_ notification: Notification) {
        let size = NSSize(width: 660, height: 480)
        window = NSWindow(contentRect: NSRect(origin: .zero, size: size), styleMask: [.titled, .closable], backing: .buffered, defer: false)
        window.title = "License Builder — нативный прототип"
        window.delegate = self
        window.isReleasedWhenClosed = false
        window.contentMinSize = size
        let root = NSView()
        window.contentView = root
        let nav = NSSegmentedControl(labels: sections, trackingMode: .selectOne, target: self, action: #selector(changeSection(_:)))
        nav.selectedSegment = 0
        nav.segmentDistribution = .fillEqually
        let close = NSButton(title: "Закрыть", target: self, action: #selector(closeWindow))
        close.keyEquivalent = "\u{1b}"
        build.target = self; build.action = #selector(explainBuild)
        build.bezelStyle = .rounded
        build.keyEquivalent = "\r"
        build.isEnabled = true
        let footer = NSStackView(views: [close, NSView(), build])
        footer.orientation = .horizontal
        footer.spacing = 12
        status.font = .systemFont(ofSize: NSFont.smallSystemFontSize)
        status.textColor = .secondaryLabelColor
        status.lineBreakMode = .byWordWrapping
        status.maximumNumberOfLines = 2
        for view in [nav, body, status, footer] { view.translatesAutoresizingMaskIntoConstraints = false; root.addSubview(view) }
        NSLayoutConstraint.activate([
            nav.topAnchor.constraint(equalTo: root.topAnchor, constant: 20),
            nav.centerXAnchor.constraint(equalTo: root.centerXAnchor), nav.widthAnchor.constraint(equalToConstant: 460),
            body.topAnchor.constraint(equalTo: nav.bottomAnchor, constant: 20),
            body.leadingAnchor.constraint(equalTo: root.leadingAnchor, constant: 24),
            body.trailingAnchor.constraint(equalTo: root.trailingAnchor, constant: -24),
            body.bottomAnchor.constraint(equalTo: status.topAnchor, constant: -16),
            status.leadingAnchor.constraint(equalTo: body.leadingAnchor), status.trailingAnchor.constraint(equalTo: body.trailingAnchor),
            status.bottomAnchor.constraint(equalTo: footer.topAnchor, constant: -12),
            footer.leadingAnchor.constraint(equalTo: body.leadingAnchor), footer.trailingAnchor.constraint(equalTo: body.trailingAnchor),
            footer.bottomAnchor.constraint(equalTo: root.bottomAnchor, constant: -20), build.widthAnchor.constraint(greaterThanOrEqualToConstant: 122)
        ])
        pages = [rights(), document(), licensee(), licensor()]
        for (index, page) in pages.enumerated() {
            page.translatesAutoresizingMaskIntoConstraints = false; body.addSubview(page)
            NSLayoutConstraint.activate([page.leadingAnchor.constraint(equalTo: body.leadingAnchor), page.trailingAnchor.constraint(equalTo: body.trailingAnchor), page.topAnchor.constraint(equalTo: body.topAnchor), page.bottomAnchor.constraint(equalTo: body.bottomAnchor)])
            page.isHidden = index != 0
        }
        window.center()
        if let screen = NSScreen.main { window.setFrame(window.frame.intersection(screen.visibleFrame), display: false) }
        window.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
    }
    private func label(_ text: String, bold: Bool = false) -> NSTextField {
        let field = NSTextField(wrappingLabelWithString: text)
        field.font = bold ? .boldSystemFont(ofSize: NSFont.systemFontSize) : .systemFont(ofSize: NSFont.systemFontSize)
        return field
    }
    private func stack(_ views: [NSView], horizontal: Bool = false) -> NSStackView {
        let result = NSStackView(views: views); result.orientation = horizontal ? .horizontal : .vertical
        result.alignment = horizontal ? .top : .leading; result.spacing = horizontal ? 16 : 12
        return result
    }
    private func textField(_ title: String, _ value: String = "", placeholder: String = "") -> NSView {
        let input = NSTextField(string: value); input.placeholderString = placeholder
        input.font = .systemFont(ofSize: NSFont.systemFontSize)
        input.setAccessibilityLabel(title)
        let result = stack([label(title), input]); result.spacing = 4
        input.translatesAutoresizingMaskIntoConstraints = false
        input.widthAnchor.constraint(equalTo: result.widthAnchor).isActive = true
        return result
    }
    private func row(_ a: NSView, _ b: NSView) -> NSView {
        let result = stack([a, b], horizontal: true)
        a.widthAnchor.constraint(equalTo: b.widthAnchor).isActive = true
        return result
    }
    private func scroll(_ content: NSView) -> NSView {
        let scroll = NSScrollView(); scroll.drawsBackground = false
        scroll.hasVerticalScroller = true; scroll.autohidesScrollers = true; scroll.borderType = .noBorder
        let document = NSView(); scroll.documentView = document
        document.translatesAutoresizingMaskIntoConstraints = false
        content.translatesAutoresizingMaskIntoConstraints = false; document.addSubview(content)
        NSLayoutConstraint.activate([
            document.widthAnchor.constraint(equalTo: scroll.contentView.widthAnchor),
            content.leadingAnchor.constraint(equalTo: document.leadingAnchor), content.trailingAnchor.constraint(equalTo: document.trailingAnchor, constant: -12),
            content.topAnchor.constraint(equalTo: document.topAnchor), content.bottomAnchor.constraint(equalTo: document.bottomAnchor)
        ])
        return scroll
    }
    private func rights() -> NSView {
        var views: [NSView] = [label("Права использования", bold: true), label("Примеры типов. Пользовательская база пока не считывается.")]
        for (index, title) in ["Логотип", "Веб", "Базовая"].enumerated() {
            let button = NSButton(checkboxWithTitle: title, target: self, action: #selector(choiceChanged))
            button.state = index == 0 ? .on : .off
            checks.append(button); views.append(button)
        }
        let importButton = NSButton(title: "Добавить DOCX…", target: self, action: #selector(explainImport))
        views.append(importButton)
        let result = stack(views); result.addArrangedSubview(NSView())
        return result
    }
    private func document() -> NSView {
        let currency = NSPopUpButton(frame: .zero, pullsDown: false); currency.addItems(withTitles: ["BYN", "RUB"])
        currency.setAccessibilityLabel("Валюта")
        let currencyField = stack([label("Валюта"), currency]); currencyField.spacing = 4
        let content = stack([
            row(textField("Номер договора", "031226"), textField("Дата договора", "3 декабря 2026 года")),
            row(textField("Сумма", "4000,00"), currencyField),
            row(textField("Номер счёта", "031226"), textField("Дата счёта", "3 декабря 2026 года")),
            row(textField("Дата акта", "3 декабря 2026 года"), textField("Шрифтовой комплекс", "Appetite Pro"))
        ])
        return scroll(content)
    }
    private func licensee() -> NSView {
        return scroll(stack([
            row(textField("Лицензиат", placeholder: "ООО «Компания»"), textField("Лицензиат в преамбуле")),
            row(textField("Представитель (в лице кого)"), textField("ФИО для подписи")),
            textField("Полная фраза об основании полномочий", placeholder: "действующего на основании Устава"),
            row(textField("Телефон"), textField("Электронная почта")), textField("Реквизиты")
        ]))
    }
    private func licensor() -> NSView {
        return scroll(stack([textField("Лицензиар", "ИП Серебряков Денис Родионович"), textField("Реквизиты")]))
    }
    @objc private func changeSection(_ sender: NSSegmentedControl) {
        current = sender.selectedSegment
        for (index, page) in pages.enumerated() { page.isHidden = index != current }
        status.stringValue = "Нативный прототип · база Word не подключена"
    }
    @objc private func choiceChanged() { build.isEnabled = checks.contains { $0.state == .on } }
    @objc private func explainBuild() {
        status.stringValue = "Прототип интерфейса: DOCX не создаётся. Подключение к модулю Word — следующий этап."
    }
    @objc private func explainImport() {
        status.stringValue = "Прототип не импортирует файлы и не меняет вашу базу."
    }
    @objc private func closeWindow() { window.close() }
    func windowWillClose(_ notification: Notification) { NSApp.terminate(nil) }
}
let app = NSApplication.shared
app.setActivationPolicy(.accessory)
let delegate = NativeLicensePanel()
app.delegate = delegate
app.run()
