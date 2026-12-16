import Foundation
import CryptoKit

@main struct OriginalFileTests {
    static func main() throws {
        guard CommandLine.arguments.count == 2 else { fatalError("Provide a test folder") }
        let directory = URL(fileURLWithPath: CommandLine.arguments[1]).appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at: directory, withIntermediateDirectories: false)
        defer { try? FileManager.default.removeItem(at: directory) }
        let name = "신청 #1.hwpx"
        let url = directory.appendingPathComponent(name)
        let initial = Data("이전".utf8)
        let update = Data("저장".utf8)
        let digest = SHA256.hash(data: initial).map { String(format: "%02x", $0) }.joined()
        try initial.write(to: url)
        precondition(replaceOriginal(at: url, name: "다른 문서.hwpx", expected: digest, data: update) == .wrongName)
        let unchanged = try Data(contentsOf: url)
        precondition(unchanged == initial)
        precondition(replaceOriginal(at: url, name: name, expected: digest, data: update) == .saved)
        let written = try Data(contentsOf: url)
        precondition(written == update)
        let competing = Data("다른 앱".utf8)
        try competing.write(to: url)
        precondition(replaceOriginal(at: url, name: name, expected: digest, data: initial) == .changed)
        let preserved = try Data(contentsOf: url)
        precondition(preserved == competing)
        print("Coordinated replacement, name mismatch and conflicting updates passed")
    }
}
