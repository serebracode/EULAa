import Foundation

let helperVersion = "3.0.0"
let helperName = "License Builder Helper"

struct HelperError: Error, CustomStringConvertible, LocalizedError {
    let code: String
    let description: String
    init(_ code: String, _ description: String) { self.code = code; self.description = description }
}

func problem(_ code: String, _ description: String) -> HelperError { HelperError(code, description) }

// The output of a command line tool, or the reason it failed.
func run(_ program: String, _ arguments: [String], accepted: Set<Int32> = [0]) throws -> String {
    let process = Process()
    process.executableURL = URL(fileURLWithPath: program)
    process.arguments = arguments
    let pipe = Pipe()
    process.standardOutput = pipe
    process.standardError = pipe
    try process.run()
    let data = pipe.fileHandleForReading.readDataToEndOfFile()
    process.waitUntilExit()
    let output = String(data: data, encoding: .utf8) ?? ""
    guard accepted.contains(process.terminationStatus) else {
        throw problem("command", "Не удалось выполнить " + URL(fileURLWithPath: program).lastPathComponent + ": " + String(output.prefix(400)))
    }
    return output
}

func jsonObject(_ data: Data) throws -> Any { try JSONSerialization.jsonObject(with: data) }

// A reply the page can read, whatever it was given: NSJSONSerialization throws an Objective-C
// exception over a value it cannot write, and Swift cannot catch that.
func jsonData(_ value: Any) -> Data {
    guard JSONSerialization.isValidJSONObject(value), let data = try? JSONSerialization.data(withJSONObject: value, options: [.sortedKeys]) else {
        return Data("{\"ok\":false,\"code\":\"internal\",\"error\":\"Помощник не смог оформить ответ.\"}".utf8)
    }
    return data
}

func asObject(_ value: Any?) -> [String: Any] { value as? [String: Any] ?? [:] }

func text(_ object: [String: Any], _ key: String) -> String { object[key] as? String ?? "" }

func required(_ object: [String: Any], _ key: String) throws -> String {
    guard let value = object[key] as? String, !value.isEmpty else { throw problem("request", "В запросе нет поля «\(key)».") }
    return value
}

func payload(_ object: [String: Any], _ key: String) throws -> Data {
    guard let value = object[key] as? String, !value.isEmpty, let data = Data(base64Encoded: value, options: .ignoreUnknownCharacters) else {
        throw problem("request", "Поле «\(key)» не является данными в Base64.")
    }
    return data
}

func stamp() -> String {
    let formatter = DateFormatter()
    formatter.dateFormat = "yyyyMMdd-HHmmss"
    formatter.locale = Locale(identifier: "en_US_POSIX")
    return formatter.string(from: Date())
}

func dayString(_ date: Date) -> String {
    let formatter = DateFormatter()
    formatter.dateStyle = .long
    formatter.timeStyle = .none
    return formatter.string(from: date)
}
