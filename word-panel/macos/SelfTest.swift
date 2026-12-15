import Foundation

// The self-check of the pane in a real Word. A script puts state/selftest.json into the library,
// hands the page the commands a user would carry out through here and reads back what the page
// answered. While that file is absent nothing can drive the page.
final class SelfTest {
    private let root: URL
    private let lock = NSLock()
    private var waiting: [[String: Any]] = []
    private var results: [[String: Any]] = []
    private var next = 1

    init(library: LibraryStore) { root = library.root }

    var enabled: Bool { FileManager.default.fileExists(atPath: root.appendingPathComponent("state/selftest.json").path) }

    // A command for the page, with the number its answer will carry.
    func push(_ command: [String: Any]) -> Int {
        lock.lock(); defer { lock.unlock() }
        let number = next
        next += 1
        waiting.append(command.merging(["id": number]) { _, mine in mine })
        return number
    }

    // The command the page is waiting for, oldest first.
    func pull() -> [String: Any]? {
        lock.lock(); defer { lock.unlock() }
        return waiting.isEmpty ? nil : waiting.removeFirst()
    }

    func post(_ result: [String: Any]) {
        lock.lock(); defer { lock.unlock() }
        results.append(result)
    }

    // The answer the page gave, oldest first.
    func take() -> [String: Any]? {
        lock.lock(); defer { lock.unlock() }
        return results.isEmpty ? nil : results.removeFirst()
    }
}
