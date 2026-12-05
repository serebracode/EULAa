import Foundation

struct BridgeError: Error, CustomStringConvertible { let description: String; init(_ text: String) { description = text } }
func unpack(_ text: String) throws -> String {
    guard text.count % 4 == 0, text.count <= 4_000_000 else { throw BridgeError("Некорректная длина поля") }
    var units: [UInt16] = []; var cursor = text.startIndex
    while cursor < text.endIndex {
        let end = text.index(cursor, offsetBy: 4)
        guard let value = UInt16(text[cursor..<end], radix: 16) else { throw BridgeError("Некорректное кодирование поля") }
        units.append(value); cursor = end
    }
    return String(decoding: units, as: UTF16.self)
}
func pack(_ text: String) -> String { text.utf16.map { String(format: "%04X", $0) }.joined() }
func identifier(_ text: String) -> Bool { !text.isEmpty && text.count <= 80 && text.utf8.allSatisfy { (65...90).contains($0) || (97...122).contains($0) || (48...57).contains($0) || $0 == 95 || $0 == 45 } }
struct CardField { let key: String; let title: String; var value: String; let isMultiline: Bool }
struct RightType { let id: String; let title: String; let active: Bool; var selected: Bool; let keys: Set<String>; let orderedKeys: [String] }
struct NativeCard {
    var visual = false
    var nonce = ""; var message = ""; var sync = ""; var view = 0
    var fieldOrder: [String] = []
    var base = Set<String>(); var fields: [CardField] = []; var types: [RightType] = []
    init(_ input: String) throws {
        let lines = input.split(separator: "\n", omittingEmptySubsequences: false).map { String($0).replacingOccurrences(of: "\r", with: "") }
        guard lines.first == "LB1", input.utf8.count < 12_000_000 else { throw BridgeError("Несовместимая версия модуля Word") }
        var seen = Set<String>(); var ids = Set<String>(); var singleton = Set<String>()
        for line in lines.dropFirst() where !line.isEmpty {
            let p = line.components(separatedBy: "\t")
            switch p[0] {
            case "N", "M", "S", "B", "V", "Q":
                guard p.count == 2, singleton.insert(p[0]).inserted else { throw BridgeError("Повтор или неверный формат заголовка") }
                switch p[0] {
                case "Q": guard ["0", "1"].contains(p[1]) else { throw BridgeError("Неверный режим шаблона") }; visual = p[1] == "1"
                case "N": guard identifier(p[1]) else { throw BridgeError("Неверный сеанс") }; nonce = p[1]
                case "M": message = try unpack(p[1])
                case "S": sync = try unpack(p[1])
                case "B": fieldOrder = try unpack(p[1]).split(separator: ",").map(String.init); base = Set(fieldOrder)
                default: guard let n = Int(p[1]), (0...5).contains(n) else { throw BridgeError("Неверный раздел") }; view = n
                }
            case "F":
                guard [4,5].contains(p.count), (p.count == 4 || ["0","1"].contains(p[4])), identifier(p[1]), seen.insert(p[1]).inserted else { throw BridgeError("Некорректное или повторное поле") }
                fields.append(CardField(key: p[1], title: try unpack(p[2]), value: try unpack(p[3]), isMultiline: p.count == 5 && p[4] == "1"))
            case "T":
                guard p.count == 6, identifier(p[1]), ids.insert(p[1]).inserted, ["0", "1"].contains(p[3]), ["0", "1"].contains(p[4]) else { throw BridgeError("Некорректный тип прав") }
                types.append(RightType(id: p[1], title: try unpack(p[2]), active: p[3] == "1", selected: p[4] == "1", keys: Set(try unpack(p[5]).split(separator: ",").map(String.init)), orderedKeys: try unpack(p[5]).split(separator: ",").map(String.init)))
            default: throw BridgeError("Неизвестная запись обмена")
            }
        }
        guard !nonce.isEmpty, singleton.contains("B"), !fields.isEmpty else { throw BridgeError("Неполные данные карточки") }
        if visual && (view == 2 || view == 3) { view = 1 }
        let needed = base.union(types.flatMap { $0.keys })
        guard needed.allSatisfy({ seen.contains($0) }) else { throw BridgeError("Word не передал все поля шаблонов") }
    }
    var formFields: [CardField] {
        if !visual { return fields }
        var order = fieldOrder
        for type in types where type.active && type.selected { order += type.orderedKeys }
        var seen = Set<String>()
        return order.compactMap { key in guard seen.insert(key).inserted else { return nil }; return fields.first { $0.key == key } }
    }
    var needed: Set<String> { base.union(types.filter { $0.active && $0.selected }.flatMap { $0.keys }) }
    func response(action: String, selectedID: String = "") -> String {
        var lines = ["LB1", "N\t" + nonce, "A\t" + action, "V\t" + String(view), "I\t" + selectedID]
        lines += fields.map { "F\t" + $0.key + "\t" + pack($0.value) }
        lines += types.map { "T\t" + $0.id + "\t" + ($0.selected ? "1" : "0") }
        return lines.joined(separator: "\n")
    }
}
