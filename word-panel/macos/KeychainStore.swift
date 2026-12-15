import Foundation
import Security

// The GitHub token lives in the login keychain and is readable by this helper only.
// Nothing else is kept there, and the token is never given back to the page.
//
// An app signed on this computer, as this one is, is known to the keychain by its exact build:
// the next build may read what the last one saved, but may not change or remove it. So a token
// that cannot be replaced is written beside the old record as the next generation of its
// account — "account", then "account#1", "#2"… — and the newest generation is the one that counts.
enum KeychainStore {
    static let service = "com.serebracode.licensebuilder.helper"
    static let accountPrefix = "github:"

    // What the keychain answers when a record belongs to a build that is not this one.
    private static let foreign: Set<OSStatus> = [errSecInvalidOwnerEdit, errSecNoAccessForItem, errSecNotTrusted]
    private static let generation = "#"
    // Records the scripted helper is told to leave alone, as if another build had made them: the tests of the helper.
    static var untouchable: Set<String> = []

    private struct Record {
        let account: String
        // 0 for the account itself, then the number of the generation.
        let number: Int
    }

    private static func query(_ account: String) -> [String: Any] {
        [kSecClass as String: kSecClassGenericPassword, kSecAttrService as String: service, kSecAttrAccount as String: account]
    }

    static func account(for repo: String) -> String { accountPrefix + repo }

    // The account and all its generations, newest first. A generation is taken only above the
    // names that exist, so the greater number is the later one: dates are kept to the second
    // and cannot tell two writes apart.
    private static func records(_ account: String) throws -> [Record] {
        let all: [String: Any] = [kSecClass as String: kSecClassGenericPassword, kSecAttrService as String: service,
                                  kSecReturnAttributes as String: true, kSecMatchLimit as String: kSecMatchLimitAll]
        var found: CFTypeRef?
        let status = SecItemCopyMatching(all as CFDictionary, &found)
        guard status == errSecSuccess || status == errSecItemNotFound else { throw problem("keychain", reason(status)) }
        let items = found as? [[String: Any]] ?? []
        return items.compactMap { item in
            guard let name = item[kSecAttrAccount as String] as? String, name == account || name.hasPrefix(account + generation) else { return nil }
            return Record(account: name, number: Int(name.dropFirst(account.count + generation.count)) ?? 0)
        }
        .sorted { $0.number > $1.number }
    }

    // The value of one record; nil when the keychain does not let this build read it.
    private static func value(_ account: String) throws -> Data? {
        var item: CFTypeRef?
        let status = SecItemCopyMatching(query(account).merging([kSecReturnData as String: true, kSecMatchLimit as String: kSecMatchLimitOne]) { _, new in new } as CFDictionary, &item)
        if status == errSecItemNotFound { return nil }
        if foreign.contains(status) { return nil }
        guard status == errSecSuccess else { throw problem("keychain", reason(status)) }
        return item as? Data
    }

    // What the account holds now: the newest generation. An empty one holds nothing: it is the
    // mark of a token removed while a record of another build had to stay.
    static func read(_ account: String) throws -> String? {
        guard let newest = try records(account).first, let data = try value(newest.account) else { return nil }
        let text = String(data: data, encoding: .utf8) ?? ""
        return text.isEmpty ? nil : text
    }

    // The account itself, or else the first generation nobody has taken.
    private static func fresh(_ account: String, taken: [String]) -> String {
        var name = account, number = 0
        while taken.contains(name) { number += 1; name = account + generation + String(number) }
        return name
    }

    // Writes the token. False when a record of another build stays beside it, unused.
    static func write(_ account: String, _ value: String) throws -> Bool {
        let old = try records(account)
        if try erase(old) { try add(account, Data(value.utf8)); return true }
        try add(fresh(account, taken: old.map(\.account)), Data(value.utf8))
        return false
    }

    // Removes the token. False when a record of another build stays in the keychain: an empty
    // generation is put above it, so that it counts for nothing.
    static func delete(_ account: String) throws -> Bool {
        let old = try records(account)
        guard !old.isEmpty else { return true }
        if try erase(old) { return true }
        try add(fresh(account, taken: old.map(\.account)), Data())
        return false
    }

    // Takes every record away; false for the ones this build may not touch, which are left as they are.
    private static func erase(_ records: [Record]) throws -> Bool {
        var stayed = false
        for record in records {
            if untouchable.contains(record.account) { stayed = true; continue }
            let status = SecItemDelete(query(record.account) as CFDictionary)
            if foreign.contains(status) { stayed = true }
            else if status != errSecSuccess && status != errSecItemNotFound { throw problem("keychain", reason(status)) }
        }
        return !stayed
    }

    private static func add(_ account: String, _ data: Data) throws {
        let attributes = query(account).merging([
            kSecValueData as String: data,
            kSecAttrAccessible as String: kSecAttrAccessibleAfterFirstUnlock,
        ]) { _, new in new }
        let status = SecItemAdd(attributes as CFDictionary, nil)
        guard status == errSecSuccess else { throw problem("keychain", reason(status)) }
    }

    private static func reason(_ status: OSStatus) -> String {
        switch status {
        case errSecInteractionNotAllowed: return "Связка ключей не дала доступ к токену. Разрешите его в предложении macOS."
        case errSecAuthFailed: return "Не удалось сохранить токен в связку ключей."
        default: return "Связка ключей ответила ошибкой \(status)."
        }
    }
}
