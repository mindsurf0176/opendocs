import Foundation
import Vision
import ImageIO
import Security
import UniformTypeIdentifiers

private enum ScanFailure: String, Error {
  case invalid, limit, unavailable, duplicate, busy
}

private let scanLock = NSLock()
private var running: (String, VNRecognizeTextRequest)?
private let vaultLock = NSLock()

// Downsample before decoding and bake EXIF orientation into upright pixels.
// The exported JPEG is newly encoded, without the camera's metadata.
private func image(_ encoded: String, maxEdge: Int) throws -> CGImage {
  guard encoded.utf8.count <= 16 * 1024 * 1024,
        let data = Data(base64Encoded: encoded),
        let source = CGImageSourceCreateWithData(data as CFData, nil),
        let type = CGImageSourceGetType(source),
        ["public.jpeg", "public.png", "public.heic", "public.heif"].contains(type as String),
        let info = CGImageSourceCopyPropertiesAtIndex(source, 0, nil) as? [String: Any],
        let w = (info[kCGImagePropertyPixelWidth as String] as? NSNumber)?.intValue,
        let h = (info[kCGImagePropertyPixelHeight as String] as? NSNumber)?.intValue, w > 0, h > 0 else { throw ScanFailure.invalid }
  guard max(w,h) <= 16000, w*h <= 50000000 else { throw ScanFailure.limit }
  let options: [String: Any] = [
    kCGImageSourceCreateThumbnailFromImageAlways as String: true,
    kCGImageSourceCreateThumbnailWithTransform as String: true,
    kCGImageSourceThumbnailMaxPixelSize as String: maxEdge,
    kCGImageSourceShouldCacheImmediately as String: true
  ]
  guard let result = CGImageSourceCreateThumbnailAtIndex(source, 0, options as CFDictionary)
  else { throw ScanFailure.invalid }
  return result
}

private func photo(_ payload: String) throws -> String {
  let pixels = try image(payload, maxEdge: 2560)
  let bytes = NSMutableData()
  guard let dest = CGImageDestinationCreateWithData(bytes, UTType.jpeg.identifier as CFString, 1, nil)
  else { throw ScanFailure.invalid }
  CGImageDestinationAddImage(dest, pixels, [kCGImageDestinationLossyCompressionQuality as String: 0.92] as CFDictionary)
  guard CGImageDestinationFinalize(dest), bytes.length <= 8 * 1024 * 1024 else { throw ScanFailure.limit }
  return bytes.base64EncodedString()
}

private func recognize(_ payload: String, id: String) throws -> [[String: Any]] {
  let request = VNRecognizeTextRequest()
  scanLock.lock()
  guard running == nil else { scanLock.unlock(); throw ScanFailure.busy }
  running = (id, request)
  scanLock.unlock()
  defer { scanLock.lock(); running = nil; scanLock.unlock() }
  let pixels = try image(payload, maxEdge: 2560)
  request.recognitionLevel = .accurate
  // Prefer the tested Korean-capable revision when available.
  if #available(macOS 13, iOS 16, *) {
    request.revision = VNRecognizeTextRequestRevision3
  }
  #if os(macOS)
  // On an M1 the per-stage CPU hint still allowed long model compilation.
  // The whole-request setting kept the Korean-capable recognizer available.
  request.usesCPUOnly = true
  #endif
  let supported = try request.supportedRecognitionLanguages()
  request.recognitionLanguages = ["ko-KR","en-US"].filter { supported.contains($0) }
  request.usesLanguageCorrection = true
  try VNImageRequestHandler(cgImage: pixels, options: [:]).perform([request])
  let observations = request.results ?? []
  guard observations.count <= 500 else { throw ScanFailure.limit }
  var lines: [[String: Any]] = []
  for observation in observations {
    guard let candidate = observation.topCandidates(1).first else { continue }
    let box = observation.boundingBox.intersection(CGRect(x: 0, y: 0, width: 1, height: 1))
    if box.isEmpty || candidate.string.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty { continue }
    guard candidate.string.utf16.count <= 512 else { throw ScanFailure.limit }
    // Vision's origin is bottom-left. PDF.js viewports start at top-left.
    lines.append([
      "text": candidate.string,
      "x": Double(box.minX),
      "y": Double(1 - box.maxY),
      "w": Double(box.width),
      "h": Double(box.height)
    ])
  }
  return lines
}

private struct Signature: Codable {
  let name: String
  let image: String
}

// Names are protected alongside the images, never stored as searchable attributes.
private func signatures(_ action: String, _ name: String, _ payload: String) throws -> Any {
  vaultLock.lock()
  defer { vaultLock.unlock() }
  // A directly installed Mac build does not have a provisioned access group.
  // Use the local login keychain and its code-signing ACL in that case.
  #if os(macOS)
  let protectedStore = SecTaskCreateFromSelf(nil).map {
    SecTaskCopyValueForEntitlement($0, "com.apple.application-identifier" as CFString, nil) != nil
  } ?? false
  #else
  let protectedStore = true
  #endif
  var query: [String: Any] = [
    kSecClass as String: kSecClassGenericPassword,
    kSecAttrService as String: "OpenDocs.signatures.v1",
    kSecAttrAccount as String: "local",
    kSecAttrSynchronizable as String: false
  ]
  if protectedStore { query[kSecUseDataProtectionKeychain as String] = true }
  var read = query
  read[kSecReturnData as String] = true
  var result: CFTypeRef?
  let status = SecItemCopyMatching(read as CFDictionary, &result)
  var items: [Signature] = []
  if status == errSecSuccess, let data = result as? Data {
    items = try JSONDecoder().decode([Signature].self, from: data)
  } else if status != errSecItemNotFound { throw ScanFailure.unavailable }
  switch action {
  case "list": return items.map(\.name)
  case "load":
    guard let entry = items.first(where: { $0.name == name }) else { throw ScanFailure.invalid }
    return entry.image
  case "remove":
    guard let index = items.firstIndex(where: { $0.name == name }) else { throw ScanFailure.invalid }
    items.remove(at: index)
  case "save":
    guard !name.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty, name.utf16.count <= 40,
          payload.hasPrefix("data:image/png;base64,") || payload.hasPrefix("data:image/jpeg;base64,")
    else { throw ScanFailure.invalid }
    guard !items.contains(where: { $0.name == name }) else { throw ScanFailure.duplicate }
    guard items.count < 8, payload.utf8.count <= 256 * 1024 else { throw ScanFailure.limit }
    _ = try image(String(payload.split(separator: ",").last ?? ""), maxEdge: 64)
    items.append(Signature(name: name, image: payload))
  default: throw ScanFailure.invalid
  }
  let written: OSStatus
  if items.isEmpty {
    written = SecItemDelete(query as CFDictionary)
  } else {
    let data = try JSONEncoder().encode(items)
    if status == errSecItemNotFound {
      var add = query
      if protectedStore { add[kSecAttrAccessible as String] = kSecAttrAccessibleWhenUnlockedThisDeviceOnly }
      add[kSecValueData as String] = data
      written = SecItemAdd(add as CFDictionary, nil)
    } else {
      written = SecItemUpdate(query as CFDictionary, [kSecValueData as String: data] as CFDictionary)
    }
  }
  guard written == errSecSuccess else { throw ScanFailure.unavailable }
  return items.map(\.name)
}

@_cdecl("opendocs_scan")
public func scanBridge(_ actionPtr: UnsafePointer<CChar>, _ keyPtr: UnsafePointer<CChar>,
                       _ payloadPtr: UnsafePointer<CChar>) -> UnsafeMutablePointer<CChar>? {
  autoreleasepool {
    do {
      let action = String(cString: actionPtr), key = String(cString: keyPtr)
      let payload = String(cString: payloadPtr)
      let value: Any
      switch action {
      case "photo": value = try photo(payload)
      case "ocr": value = try recognize(payload, id: key)
      case "cancel":
        scanLock.lock()
        let request = running?.0 == key ? running?.1 : nil
        scanLock.unlock()
        request?.cancel()
        value = true
      default: value = try signatures(action, key, payload)
      }
      let json = try JSONSerialization.data(withJSONObject: ["value": value], options: .withoutEscapingSlashes)
      return strdup(String(decoding: json, as: UTF8.self))
    } catch {
      let code = (error as? ScanFailure)?.rawValue ?? "unavailable"
      return strdup("{\"error\":\"\(code)\"}")
    }
  }
}

@_cdecl("opendocs_scan_free")
public func freeScan(_ ptr: UnsafeMutablePointer<CChar>) { free(ptr) }
