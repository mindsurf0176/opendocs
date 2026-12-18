#if os(macOS)
import AppKit
import Foundation
import PDFKit
import Quartz

public typealias OpenDocsServiceCallback = @convention(c) (UnsafePointer<CChar>?) -> Void

private func allocCString(_ text: String) -> UnsafeMutablePointer<CChar>? {
  return strdup(text)
}

private func runOnMainSync<T>(_ block: () -> T) -> T {
  if Thread.isMainThread {
    return block()
  }
  return DispatchQueue.main.sync(execute: block)
}

@_cdecl("opendocs_mac_free_cstr")
public func opendocs_mac_free_cstr(_ ptr: UnsafeMutablePointer<CChar>?) {
  if let ptr { free(ptr) }
}

@_cdecl("opendocs_mac_note_recent_url")
public func opendocs_mac_note_recent_url(_ pathPtr: UnsafePointer<CChar>?) {
  guard let pathPtr else { return }
  let path = String(cString: pathPtr)
  guard !path.isEmpty else { return }
  let url = URL(fileURLWithPath: path)
  DispatchQueue.main.async {
    NSDocumentController.shared.noteNewRecentDocumentURL(url)
  }
}

@_cdecl("opendocs_mac_list_recent_urls")
public func opendocs_mac_list_recent_urls() -> UnsafeMutablePointer<CChar>? {
  let paths: [String] = runOnMainSync {
    NSDocumentController.shared.recentDocumentURLs.map { $0.path }
  }
  guard let data = try? JSONSerialization.data(withJSONObject: paths, options: []),
        let json = String(data: data, encoding: .utf8)
  else {
    return allocCString("[]")
  }
  return allocCString(json)
}

@_cdecl("opendocs_mac_clear_recent_urls")
public func opendocs_mac_clear_recent_urls() {
  DispatchQueue.main.async {
    NSDocumentController.shared.clearRecentDocuments(nil)
  }
}

@_cdecl("opendocs_mac_create_bookmark")
public func opendocs_mac_create_bookmark(_ pathPtr: UnsafePointer<CChar>?) -> UnsafeMutablePointer<CChar>? {
  guard let pathPtr else { return nil }
  let url = URL(fileURLWithPath: String(cString: pathPtr))
  if let data = try? url.bookmarkData(options: [.withSecurityScope], includingResourceValuesForKeys: nil, relativeTo: nil) {
    return allocCString(data.base64EncodedString())
  }
  if let data = try? url.bookmarkData(options: [], includingResourceValuesForKeys: nil, relativeTo: nil) {
    return allocCString(data.base64EncodedString())
  }
  return nil
}

@_cdecl("opendocs_mac_resolve_bookmark")
public func opendocs_mac_resolve_bookmark(_ b64Ptr: UnsafePointer<CChar>?) -> UnsafeMutablePointer<CChar>? {
  guard let b64Ptr else { return nil }
  guard let data = Data(base64Encoded: String(cString: b64Ptr)) else { return nil }
  var stale = false
  if let url = try? URL(resolvingBookmarkData: data, options: [.withSecurityScope], relativeTo: nil, bookmarkDataIsStale: &stale) {
    _ = url.startAccessingSecurityScopedResource()
    return allocCString(url.path)
  }
  if let url = try? URL(resolvingBookmarkData: data, options: [], relativeTo: nil, bookmarkDataIsStale: &stale) {
    return allocCString(url.path)
  }
  return nil
}

private final class OpenDocsQuickLookController: NSResponder, QLPreviewPanelDataSource, QLPreviewPanelDelegate {
  static let shared = OpenDocsQuickLookController()
  var currentURL: URL?

  private override init() {
    super.init()
  }

  @available(*, unavailable)
  required init?(coder: NSCoder) {
    nil
  }

  func ensureInResponderChain(of window: NSWindow) {
    var cursor: NSResponder? = window
    while let node = cursor {
      if node === self { return }
      cursor = node.nextResponder
    }
    // Insert right after window without ever modifying window.delegate (preserves tao windowing).
    self.nextResponder = window.nextResponder
    window.nextResponder = self
  }

  override func acceptsPreviewPanelControl(_ panel: QLPreviewPanel!) -> Bool {
    currentURL != nil
  }

  override func beginPreviewPanelControl(_ panel: QLPreviewPanel!) {
    panel.dataSource = self
    panel.delegate = self
    panel.reloadData()
  }

  override func endPreviewPanelControl(_ panel: QLPreviewPanel!) {
    if panel.dataSource === self { panel.dataSource = nil }
    if panel.delegate === self { panel.delegate = nil }
  }

  func numberOfPreviewItems(in panel: QLPreviewPanel!) -> Int {
    currentURL == nil ? 0 : 1
  }

  func previewPanel(_ panel: QLPreviewPanel!, previewItemAt index: Int) -> (any QLPreviewItem)! {
    currentURL as NSURL?
  }
}

@_cdecl("opendocs_mac_quicklook_preview")
public func opendocs_mac_quicklook_preview(_ pathPtr: UnsafePointer<CChar>?) -> Int32 {
  guard let pathPtr else { return 0 }
  let url = URL(fileURLWithPath: String(cString: pathPtr))
  guard FileManager.default.fileExists(atPath: url.path) else { return 0 }

  return runOnMainSync {
    guard let window = NSApp.keyWindow ?? NSApp.mainWindow ?? NSApp.windows.first else {
      return 0
    }
    let ctrl = OpenDocsQuickLookController.shared
    let wasSameVisible = QLPreviewPanel.sharedPreviewPanelExists()
      && QLPreviewPanel.shared().isVisible
      && ctrl.currentURL == url
    if wasSameVisible {
      QLPreviewPanel.shared().orderOut(nil)
      return 1
    }
    ctrl.currentURL = url
    ctrl.ensureInResponderChain(of: window)
    guard let panel = QLPreviewPanel.shared() else { return 0 }
    panel.updateController()
    panel.dataSource = ctrl
    panel.delegate = ctrl
    panel.reloadData()
    panel.makeKeyAndOrderFront(nil)
    return 1
  }
}

private final class OpenDocsServicesProvider: NSObject {
  var callback: OpenDocsServiceCallback?

  private func extractPaths(from pboard: NSPasteboard) -> [String] {
    if let urls = pboard.readObjects(forClasses: [NSURL.self], options: [.urlReadingFileURLsOnly: true]) as? [URL],
       !urls.isEmpty {
      return urls.map { $0.path }
    }
    if let list = pboard.propertyList(forType: .init("NSFilenamesPboardType")) as? [String] {
      return list
    }
    return []
  }

  private func dispatch(action: String, pboard: NSPasteboard) {
    let paths = extractPaths(from: pboard)
    guard !paths.isEmpty, let cb = callback else { return }
    let payload: [String: Any] = ["action": action, "paths": paths]
    guard let data = try? JSONSerialization.data(withJSONObject: payload, options: []),
          let json = String(data: data, encoding: .utf8)
    else { return }
    json.withCString { cb($0) }
  }

  @objc func openInOpenDocs(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
    dispatch(action: "open", pboard: pboard)
  }

  @objc func convertToPdfService(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
    dispatch(action: "convert-pdf", pboard: pboard)
  }

  @objc func mergeToPdfService(_ pboard: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
    dispatch(action: "merge-pdf", pboard: pboard)
  }
}

private let servicesProviderInstance = OpenDocsServicesProvider()

@_cdecl("opendocs_mac_register_services")
public func opendocs_mac_register_services(_ callback: @escaping OpenDocsServiceCallback) {
  DispatchQueue.main.async {
    servicesProviderInstance.callback = callback
    NSApp.servicesProvider = servicesProviderInstance
    NSUpdateDynamicServices()
  }
}

@_cdecl("opendocs_mac_print_pdfs")
public func opendocs_mac_print_pdfs(_ pathsJsonPtr: UnsafePointer<CChar>?) -> Int32 {
  guard let pathsJsonPtr,
        let data = String(cString: pathsJsonPtr).data(using: .utf8),
        let paths = try? JSONSerialization.jsonObject(with: data) as? [String],
        !paths.isEmpty
  else {
    return 0
  }

  let combined = PDFDocument()
  var insertIndex = 0
  for p in paths {
    guard let doc = PDFDocument(url: URL(fileURLWithPath: p)) else { continue }
    for idx in 0..<doc.pageCount {
      if let page = doc.page(at: idx) {
        combined.insert(page, at: insertIndex)
        insertIndex += 1
      }
    }
  }
  guard combined.pageCount > 0 else { return 0 }

  return runOnMainSync {
    let info = NSPrintInfo.shared.copy() as! NSPrintInfo
    info.horizontalPagination = .fit
    info.verticalPagination = .fit
    info.isHorizontallyCentered = true
    info.isVerticallyCentered = true
    guard let op = combined.printOperation(for: info, scalingMode: .pageScaleToFit, autoRotate: true) else {
      return 0
    }
    op.showsPrintPanel = true
    op.showsProgressPanel = true
    if let window = NSApp.keyWindow ?? NSApp.mainWindow {
      op.runModal(for: window, delegate: nil, didRun: nil, contextInfo: nil)
    } else {
      _ = op.run()
    }
    return 1
  }
}
#endif
