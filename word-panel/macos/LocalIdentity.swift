import Foundation
import Security

// The certificate the panel is served under: a private one for localhost that this user trusts.
enum LocalIdentity {
    static var folder: URL { FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Application Support/LicenseBuilderHelper") }
    // The certificate of the earlier local probe: the user has already given trust to it.
    static let earlier = FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Application Support/LicenseBuilderPanelProbe")
    static let subject = "License Builder Local"
    // Long enough to be forgotten for a year, short enough for every rule Apple applies to it.
    static let days = 397
    static let files = ["cert.pem", "identity.p12", "key.pem", "password"]

    struct Info { let subject: String; let expires: Date }

    static func password(in folder: URL) throws -> String { try String(contentsOf: folder.appendingPathComponent("password"), encoding: .utf8) }

    // Makes sure there is a certificate to serve under.
    static func prepare(in folder: URL = folder) throws {
        let manager = FileManager.default
        try manager.createDirectory(at: folder, withIntermediateDirectories: true, attributes: [.posixPermissions: 0o700])
        if manager.fileExists(atPath: folder.appendingPathComponent("identity.p12").path) { return }
        if folder.standardizedFileURL == LocalIdentity.folder.standardizedFileURL, manager.fileExists(atPath: earlier.appendingPathComponent("identity.p12").path) {
            for name in files { try manager.copyItem(at: earlier.appendingPathComponent(name), to: folder.appendingPathComponent(name)) }
            try lock(folder)
            return
        }
        try create(in: folder)
    }

    private static func create(in folder: URL) throws {
        let manager = FileManager.default
        try manager.createDirectory(at: folder, withIntermediateDirectories: true, attributes: [.posixPermissions: 0o700])
        let configuration = """
        [req]
        distinguished_name=dn
        x509_extensions=ext
        prompt=no
        [dn]
        CN=\(subject)
        [ext]
        subjectAltName=DNS:localhost,IP:127.0.0.1
        basicConstraints=critical,CA:FALSE
        keyUsage=critical,digitalSignature,keyEncipherment
        extendedKeyUsage=serverAuth

        """
        try configuration.write(to: folder.appendingPathComponent("openssl.cnf"), atomically: true, encoding: .utf8)
        let key = folder.appendingPathComponent("key.pem").path, certificate = folder.appendingPathComponent("cert.pem").path
        _ = try run("/usr/bin/openssl", ["req", "-x509", "-newkey", "rsa:2048", "-nodes", "-sha256", "-days", String(days), "-config", folder.appendingPathComponent("openssl.cnf").path,
                                         "-keyout", key, "-out", certificate])
        let secret = UUID().uuidString + UUID().uuidString
        _ = try run("/usr/bin/openssl", ["pkcs12", "-export", "-inkey", key, "-in", certificate, "-out", folder.appendingPathComponent("identity.p12").path, "-passout", "pass:" + secret])
        try secret.write(to: folder.appendingPathComponent("password"), atomically: true, encoding: .utf8)
        try lock(folder)
    }

    private static func lock(_ folder: URL) throws {
        for name in files { try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: folder.appendingPathComponent(name).path) }
    }

    static func info(in folder: URL = folder) throws -> Info? {
        let certificate = folder.appendingPathComponent("cert.pem")
        guard FileManager.default.fileExists(atPath: certificate.path) else { return nil }
        let output = try run("/usr/bin/openssl", ["x509", "-in", certificate.path, "-noout", "-enddate", "-subject"])
        // notAfter=Jan  5 10:48:00 2027 GMT
        guard let line = output.components(separatedBy: "\n").first(where: { $0.hasPrefix("notAfter=") }) else { throw problem("certificate", "Не удалось прочитать срок сертификата.") }
        let fields = line.dropFirst("notAfter=".count).split(whereSeparator: { $0 == " " || $0 == "\t" }).map(String.init)
        let months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        let clock = fields.count == 5 ? fields[2].split(separator: ":").compactMap { Int($0) } : []
        guard let month = months.firstIndex(of: fields.first ?? ""), let day = fields.count > 1 ? Int(fields[1]) : nil, let year = fields.count > 3 ? Int(fields[3]) : nil, clock.count == 3 else {
            throw problem("certificate", "Не удалось прочитать срок сертификата.")
        }
        var calendar = Calendar(identifier: .gregorian)
        calendar.timeZone = TimeZone(identifier: "GMT")!
        guard let expires = calendar.date(from: DateComponents(year: year, month: month + 1, day: day, hour: clock[0], minute: clock[1], second: clock[2])) else {
            throw problem("certificate", "Не удалось прочитать срок сертификата.")
        }
        let named = output.components(separatedBy: "\n").first(where: { $0.hasPrefix("subject=") }) ?? ""
        return Info(subject: (named.components(separatedBy: "=").last ?? "").trimmingCharacters(in: .whitespaces), expires: expires)
    }

    static func load(in folder: URL = folder) throws -> SecIdentity {
        let data = try Data(contentsOf: folder.appendingPathComponent("identity.p12"))
        let secret = try password(in: folder)
        var imported: CFArray?
        let status = SecPKCS12Import(data as CFData, [kSecImportExportPassphrase as String: secret, kSecImportToMemoryOnly as String: true] as CFDictionary, &imported)
        guard status == errSecSuccess, let item = (imported as? [[String: Any]])?.first, let identity = item[kSecImportItemIdentity as String] else {
            throw problem("certificate", "Не удалось прочитать локальный сертификат (ошибка \(status)).")
        }
        return identity as! SecIdentity
    }

    // Whether this Mac already trusts the certificate for localhost.
    static func isTrusted(in folder: URL = folder) -> Bool {
        guard let pem = try? String(contentsOf: folder.appendingPathComponent("cert.pem"), encoding: .utf8) else { return false }
        let body = pem.components(separatedBy: "\n").filter { !$0.hasPrefix("-----") }.joined()
        guard let der = Data(base64Encoded: body), let certificate = SecCertificateCreateWithData(nil, der as CFData) else { return false }
        var trust: SecTrust?
        guard SecTrustCreateWithCertificates(certificate, SecPolicyCreateSSL(true, "localhost" as CFString), &trust) == errSecSuccess, let trust else { return false }
        var error: CFError?
        return SecTrustEvaluateWithError(trust, &error)
    }

    // Asks macOS to trust the certificate; the user confirms it once in a system dialog.
    static func trust(in folder: URL = folder) throws {
        let keychain = FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Keychains/login.keychain-db")
        _ = try run("/usr/bin/security", ["add-trusted-cert", "-r", "trustRoot", "-p", "ssl", "-s", "localhost", "-k", keychain.path, folder.appendingPathComponent("cert.pem").path])
    }

    // A new certificate in place of the old one.
    static func renew() throws -> Info {
        let manager = FileManager.default
        let staging = folder.appendingPathComponent("renew-" + UUID().uuidString)
        try create(in: staging)
        for name in files {
            let target = folder.appendingPathComponent(name)
            if manager.fileExists(atPath: target.path) { try manager.removeItem(at: target) }
            try manager.moveItem(at: staging.appendingPathComponent(name), to: target)
        }
        try? manager.removeItem(at: staging)
        try trust()
        guard let info = try info() else { throw problem("certificate", "Новый сертификат не создан.") }
        return info
    }
}

// The add-in as Word sideloads it: one file in Word's own folder of add-ins.
enum WordManifest {
    static var folder: URL { FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Containers/com.microsoft.Word/Data/Documents/wef") }
    // Retain the filename used by the original local add-in. Remove the duplicate from 3.0.
    static let name = "LicenseBuilderLocalProbe.xml"
    static let earlier = "LicenseBuilder.xml"
    static var target: URL { folder.appendingPathComponent(name) }

    // Puts the add-in where Word loads it from at start. Says whether anything changed and
    // Word has to be restarted for it.
    static func install(from source: URL, in folder: URL = WordManifest.folder) throws -> Bool {
        let manager = FileManager.default
        let data = try Data(contentsOf: source)
        try manager.createDirectory(at: folder, withIntermediateDirectories: true)
        let target = folder.appendingPathComponent(name)
        var changed = (try? Data(contentsOf: target)) != data
        if changed { try data.write(to: target, options: .atomic) }
        let probe = folder.appendingPathComponent(earlier)
        if manager.fileExists(atPath: probe.path) { try manager.removeItem(at: probe); changed = true }
        return changed
    }

    // Whether the installed add-in is the one that ships with this helper.
    static func isCurrent(_ source: URL) -> Bool { (try? Data(contentsOf: target)) == (try? Data(contentsOf: source)) }
}
