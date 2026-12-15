import Foundation

// The self-check of the pane in a real Word. A script puts state/selftest.json into the library,
// hands the page the commands a user would carry out through here and reads back what the page
// answered. While that file is absent nothing can drive the page.
//
// Every pane this helper serves polls here, the pane of another open document too. So the file
// may name the one document whose pane gets the commands ("document": "Договор.docx"); the
// others are handed nothing, whatever they ask for.
final class SelfTest {
    private let root: URL
    private let lock = NSLock()
    private var waiting: [[String: Any]] = []
    private var results: [[String: Any]] = []
    private var next = 1
    // The panes that were handed nothing, each said once while the helper is asked to trace.
    private var noted: Set<String> = []

    init(library: LibraryStore) { root = library.root }

    var enabled: Bool { FileManager.default.fileExists(atPath: root.appendingPathComponent("state/selftest.json").path) }

    // The one document whose pane gets the commands, when the file names it; read each time, so
    // that a helper that started earlier is bound by it too.
    private var document: String {
        let file = root.appendingPathComponent("state/selftest.json")
        let data = (try? Data(contentsOf: file)) ?? Data()
        return ((try? JSONSerialization.jsonObject(with: data)) as? [String: Any])?["document"] as? String ?? ""
    }

    private var traced: Bool { ProcessInfo.processInfo.environment["LB_TRACE"] != nil }

    // A command for the page, with the number its answer will carry.
    func push(_ command: [String: Any]) -> Int {
        lock.lock(); defer { lock.unlock() }
        let number = next
        next += 1
        waiting.append(command.merging(["id": number]) { _, mine in mine })
        return number
    }

    // The command the page of the named document is waiting for, oldest first.
    func pull(from document: String?, inWord: Bool?) -> [String: Any]? {
        lock.lock(); defer { lock.unlock() }
        // The name of a file comes composed or decomposed; both spell the same name.
        let wanted = self.document.precomposedStringWithCanonicalMapping
        let asked = (document ?? "").precomposedStringWithCanonicalMapping
        if traced, !wanted.isEmpty, wanted != asked, noted.insert(asked).inserted {
            // The first thing a script has to know when no pane answers: how the pane names its document.
            print("SELFTEST a pane was handed nothing: it says it is open in «\(asked)»\(inWord == false ? " and takes itself for a browser" : ""); the commands are for «\(wanted)»")
        }
        guard wanted.isEmpty || wanted == asked else { return nil }
        guard let command = waiting.first else { return nil }
        if traced { print("SELFTEST command \(command["id"] ?? 0) \(command["do"] ?? "") → «\(asked)»") }
        waiting.removeFirst()
        return command
    }

    func post(_ result: [String: Any]) {
        lock.lock(); defer { lock.unlock() }
        if traced { print("SELFTEST answer \(result["id"] ?? 0) ok=\(result["ok"] ?? false)") }
        results.append(result)
    }

    // The answer the page gave, oldest first.
    func take() -> [String: Any]? {
        lock.lock(); defer { lock.unlock() }
        return results.isEmpty ? nil : results.removeFirst()
    }
}
