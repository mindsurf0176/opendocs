import Compression
import Foundation
import Quartz
import UniformTypeIdentifiers

public class PreviewProvider: QLPreviewProvider, QLPreviewingController {
  public func providePreview(for request: QLFilePreviewRequest) async throws -> QLPreviewReply {
    let url = request.fileURL
    let ext = url.pathExtension.lowercased()
    let data = try Data(contentsOf: url, options: .mappedIfSafe)
    let html: String
    if ext == "hwpx" {
      html = renderHwpxPreviewHtml(name: url.lastPathComponent, data: data)
    } else {
      html = renderHwpPreviewHtml(name: url.lastPathComponent, data: data)
    }
    let htmlData = Data(html.utf8)
    return QLPreviewReply(dataOfContentType: .html, contentSize: CGSize(width: 820, height: 1060)) { _ in
      htmlData
    }
  }
}

private func escapeHtml(_ s: String) -> String {
  s.replacingOccurrences(of: "&", with: "&amp;")
    .replacingOccurrences(of: "<", with: "&lt;")
    .replacingOccurrences(of: ">", with: "&gt;")
}

private func readUInt16LE(_ bytes: [UInt8], _ off: Int) -> Int {
  Int(bytes[off]) | (Int(bytes[off + 1]) << 8)
}

private func readUInt32LE(_ bytes: [UInt8], _ off: Int) -> Int {
  Int(bytes[off]) | (Int(bytes[off + 1]) << 8) | (Int(bytes[off + 2]) << 16) | (Int(bytes[off + 3]) << 24)
}

private func inflateDeflateRaw(_ compressed: Data, expectedSize: Int) -> Data? {
  guard expectedSize > 0, expectedSize <= 12 * 1024 * 1024 else { return nil }
  let dst = UnsafeMutablePointer<UInt8>.allocate(capacity: expectedSize)
  defer { dst.deallocate() }
  let written = compressed.withUnsafeBytes { rawBuf -> Int in
    guard let src = rawBuf.bindMemory(to: UInt8.self).baseAddress else { return 0 }
    return compression_decode_buffer(dst, expectedSize, src, compressed.count, nil, COMPRESSION_ZLIB)
  }
  guard written > 0 else { return nil }
  return Data(bytes: dst, count: written)
}

private func extractZipEntries(data: Data, filterPrefix: String) -> [(name: String, data: Data)] {
  let bytes = [UInt8](data)
  guard bytes.count >= 22 else { return [] }
  // Locate End of Central Directory (PK\x05\x06)
  let minOffset = max(0, bytes.count - 65557)
  var eocdOffset = -1
  var i = bytes.count - 22
  while i >= minOffset {
    if bytes[i] == 0x50 && bytes[i + 1] == 0x4b && bytes[i + 2] == 0x05 && bytes[i + 3] == 0x06 {
      eocdOffset = i
      break
    }
    i -= 1
  }
  guard eocdOffset >= 0 else { return [] }
  let cdCount = readUInt16LE(bytes, eocdOffset + 10)
  var cursor = readUInt32LE(bytes, eocdOffset + 16)
  var results: [(name: String, data: Data)] = []

  for _ in 0..<cdCount {
    guard cursor + 46 <= bytes.count else { break }
    guard bytes[cursor] == 0x50 && bytes[cursor + 1] == 0x4b && bytes[cursor + 2] == 0x01 && bytes[cursor + 3] == 0x02 else { break }
    let method = readUInt16LE(bytes, cursor + 10)
    let compSize = readUInt32LE(bytes, cursor + 20)
    let uncompSize = readUInt32LE(bytes, cursor + 24)
    let nameLen = readUInt16LE(bytes, cursor + 28)
    let extraLen = readUInt16LE(bytes, cursor + 30)
    let commentLen = readUInt16LE(bytes, cursor + 32)
    let localOffset = readUInt32LE(bytes, cursor + 42)
    guard cursor + 46 + nameLen <= bytes.count else { break }
    let name = String(bytes: bytes[(cursor + 46)..<(cursor + 46 + nameLen)], encoding: .utf8) ?? ""
    cursor += 46 + nameLen + extraLen + commentLen

    guard name.hasPrefix(filterPrefix), name.hasSuffix(".xml"), compSize > 0, compSize <= 8 * 1024 * 1024 else { continue }
    guard localOffset + 30 <= bytes.count,
          bytes[localOffset] == 0x50 && bytes[localOffset + 1] == 0x4b && bytes[localOffset + 2] == 0x03 && bytes[localOffset + 3] == 0x04
    else { continue }
    let lNameLen = readUInt16LE(bytes, localOffset + 26)
    let lExtraLen = readUInt16LE(bytes, localOffset + 28)
    let dataStart = localOffset + 30 + lNameLen + lExtraLen
    guard dataStart + compSize <= bytes.count else { continue }
    let slice = Data(bytes[dataStart..<(dataStart + compSize)])
    if method == 0 {
      results.append((name, slice))
    } else if method == 8, let inflated = inflateDeflateRaw(slice, expectedSize: max(uncompSize, compSize * 4)) {
      results.append((name, inflated))
    }
    if results.count >= 16 { break }
  }
  return results.sorted { $0.name < $1.name }
}

private final class HwpxSectionParser: NSObject, XMLParserDelegate {
  var paragraphs: [String] = []
  private var currentPara = ""
  private var inText = false

  func parser(_ parser: XMLParser, didStartElement elementName: String, namespaceURI: String?, qualifiedName qName: String?, attributes attributeDict: [String: String] = [:]) {
    let local = elementName.split(separator: ":").last.map(String.init) ?? elementName
    if local == "p" {
      currentPara = ""
    } else if local == "t" {
      inText = true
    } else if local == "tab" {
      currentPara += "    "
    }
  }

  func parser(_ parser: XMLParser, foundCharacters string: String) {
    if inText { currentPara += string }
  }

  func parser(_ parser: XMLParser, didEndElement elementName: String, namespaceURI: String?, qualifiedName qName: String?) {
    let local = elementName.split(separator: ":").last.map(String.init) ?? elementName
    if local == "t" {
      inText = false
    } else if local == "p" {
      let clean = currentPara.trimmingCharacters(in: .whitespacesAndNewlines)
      if !clean.isEmpty { paragraphs.append(clean) }
      currentPara = ""
    }
  }
}

private func renderHwpxPreviewHtml(name: String, data: Data) -> String {
  let sections = extractZipEntries(data: data, filterPrefix: "Contents/section")
  var paragraphs: [String] = []
  for (_, xmlData) in sections {
    let delegate = HwpxSectionParser()
    let parser = XMLParser(data: xmlData)
    parser.delegate = delegate
    parser.parse()
    paragraphs.append(contentsOf: delegate.paragraphs)
    if paragraphs.count >= 400 { break }
  }
  let body = paragraphs.isEmpty
    ? "<p class=\"empty\">본문 텍스트를 추출할 수 없는 HWPX 파일입니다. OpenDocs에서 열어 확인하세요.</p>"
    : paragraphs.prefix(400).map { "<p>\(escapeHtml($0))</p>" }.joined(separator: "\n")
  return wrapHtml(title: name, subtitle: "HWPX 문서 미리보기", body: body)
}

private func renderHwpPreviewHtml(name: String, data: Data) -> String {
  // Scan UTF-16LE runs inside HWP container streams for human-readable Hangul/ASCII preview text
  let bytes = [UInt8](data.prefix(512 * 1024))
  var snippets: [String] = []
  var current = [UInt16]()
  var idx = 0
  while idx + 1 < bytes.count && snippets.count < 80 {
    let code = UInt16(bytes[idx]) | (UInt16(bytes[idx + 1]) << 8)
    let isPrintable = (code >= 0xAC00 && code <= 0xD7A3) || (code >= 0x20 && code <= 0x7E) || code == 0x0A
    if isPrintable {
      current.append(code)
    } else {
      if current.count >= 6 {
        let str = String(utf16CodeUnits: current, count: current.count).trimmingCharacters(in: .whitespacesAndNewlines)
        if str.contains(where: { ($0.unicodeScalars.first?.value ?? 0) >= 0xAC00 }) {
          snippets.append(str)
        }
      }
      current.removeAll(keepingCapacity: true)
    }
    idx += 2
  }
  let body = snippets.isEmpty
    ? "<p class=\"empty\">한글(HWP) 바이너리 문서 (\(ByteCountFormatter.string(fromByteCount: Int64(data.count), countStyle: .file))). OpenDocs 앱에서 전체 문서를 확인하세요.</p>"
    : snippets.prefix(60).map { "<p>\(escapeHtml($0))</p>" }.joined(separator: "\n")
  return wrapHtml(title: name, subtitle: "HWP 문서 요약", body: body)
}

private func wrapHtml(title: String, subtitle: String, body: String) -> String {
  """
  <!doctype html>
  <html lang="ko">
  <head>
    <meta charset="utf-8">
    <style>
      body { font-family: -apple-system, BlinkMacSystemFont, "Apple SD Gothic Neo", sans-serif; line-height: 1.65; color: #18181b; background: #ffffff; margin: 28px 34px; font-size: 14px; }
      header { border-bottom: 1px solid #e4e4e7; padding-bottom: 10px; margin-bottom: 18px; }
      h1 { font-size: 16px; margin: 0 0 2px; }
      .sub { font-size: 12px; color: #71717a; margin: 0; }
      p { margin: 0 0 10px; word-break: keep-all; }
      .empty { color: #71717a; }
    </style>
  </head>
  <body>
    <header>
      <h1>\(escapeHtml(title))</h1>
      <p class="sub">\(escapeHtml(subtitle))</p>
    </header>
    <main>\(body)</main>
  </body>
  </html>
  """
}
