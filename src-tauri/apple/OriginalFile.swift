import Foundation
import CryptoKit

// The imported file may be a temporary copy. Only replace the document explicitly
// selected in Files, while holding the provider's coordinated read/write access.
enum OriginalWrite: Int32 {
  case cancelled, saved, changed, unavailable, wrongName, verifyFailed
}

func replaceOriginal(at url: URL, name: String, expected: String, data: Data) -> OriginalWrite {
  guard url.isFileURL, url.lastPathComponent == name else { return .wrongName }
  let scoped = url.startAccessingSecurityScopedResource()
  defer { if scoped { url.stopAccessingSecurityScopedResource() } }
  let coordinator = NSFileCoordinator(filePresenter: nil)
  var error: NSError?
  var result = OriginalWrite.unavailable
  coordinator.coordinate(writingItemAt: url, options: .forReplacing, error: &error) { target in
    do {
      let attributes = try target.resourceValues(forKeys: [.isRegularFileKey, .isSymbolicLinkKey, .fileSizeKey])
      guard attributes.isRegularFile == true, attributes.isSymbolicLink != true,
            let size = attributes.fileSize, size <= 64 * 1024 * 1024 else { return }
      let source = try Data(contentsOf: target, options: .mappedIfSafe)
      let hash = SHA256.hash(data: source).map { String(format: "%02x", $0) }.joined()
      guard hash == expected else { result = .changed; return }
      try data.write(to: target, options: .atomic)
      result = .verifyFailed
      if try Data(contentsOf: target, options: .mappedIfSafe) == data { result = .saved }
    } catch { return }
  }
  return error == nil ? result : .unavailable
}

#if os(iOS)
import UIKit
import UniformTypeIdentifiers

public typealias OriginalCallback = @convention(c) (UnsafeMutableRawPointer, Int32) -> Void

private final class OriginalPicker: NSObject, UIDocumentPickerDelegate {
  static var active: OriginalPicker?
  let name: String
  let sourceHash: String
  let data: Data
  var completion: ((OriginalWrite) -> Void)?

  init(name: String, hash: String, data: Data, completion: @escaping (OriginalWrite) -> Void) {
    self.name = name
    self.sourceHash = hash
    self.data = data
    self.completion = completion
  }

  func finish(_ result: OriginalWrite) {
    guard let callback = completion else { return }
    completion = nil
    OriginalPicker.active = nil
    callback(result)
  }

  func documentPickerWasCancelled(_ controller: UIDocumentPickerViewController) {
    finish(.cancelled)
  }

  func documentPicker(_ controller: UIDocumentPickerViewController, didPickDocumentsAt urls: [URL]) {
    guard let selected = urls.first else { finish(.cancelled); return }
    controller.delegate = nil
    DispatchQueue.global(qos: .userInitiated).async { [self] in
      let result = replaceOriginal(at: selected, name: name, expected: sourceHash, data: data)
      DispatchQueue.main.async { self.finish(result) }
    }
  }
}

// Called from Tauri's main-thread with_webview callback. Copy the IPC buffer
// before returning, and settle the Rust sender exactly once on all paths.
@_cdecl("opendocs_choose_original")
public func chooseOriginal(_ pointer: UnsafeMutableRawPointer, _ encoded: UnsafePointer<CChar>,
  _ expected: UnsafePointer<CChar>, _ bytes: UnsafePointer<UInt8>, _ length: Int,
  _ context: UnsafeMutableRawPointer, _ completion: @escaping OriginalCallback) {
  let presenter = Unmanaged<UIViewController>.fromOpaque(pointer).takeUnretainedValue()
  guard Thread.isMainThread, presenter.presentedViewController == nil, OriginalPicker.active == nil,
        let name = String(cString: encoded).removingPercentEncoding,
        !name.isEmpty, !name.contains("/"), !name.contains("\0") else {
    completion(context, OriginalWrite.unavailable.rawValue)
    return
  }
  let task = OriginalPicker(name: name, hash: String(cString: expected), data: Data(bytes: bytes, count: length)) {
    completion(context, $0.rawValue)
  }
  let ext = (name as NSString).pathExtension
  let picker = UIDocumentPickerViewController(forOpeningContentTypes: [UTType(filenameExtension: ext) ?? .data], asCopy: false)
  picker.allowsMultipleSelection = false
  picker.isModalInPresentation = true
  picker.delegate = task
  OriginalPicker.active = task
  presenter.present(picker, animated: true)
}
#endif
