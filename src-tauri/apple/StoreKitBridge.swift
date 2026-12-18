import Foundation
import StoreKit

public typealias OpenDocsBillingCallback = @convention(c) (
  UnsafeMutableRawPointer?,
  UnsafePointer<CChar>?
) -> Void

private func emitJSON(
  _ payload: [String: Any],
  ctx: UnsafeMutableRawPointer?,
  callback: OpenDocsBillingCallback
) {
  guard let data = try? JSONSerialization.data(withJSONObject: payload, options: []),
        let json = String(data: data, encoding: .utf8)
  else {
    "{}".withCString { callback(ctx, $0) }
    return
  }
  json.withCString { callback(ctx, $0) }
}

private func hasVerifiedEntitlement(for productId: String) async -> Bool? {
  guard #available(iOS 15.0, macOS 12.0, *) else { return nil }
  var uncertain = false
  for await result in Transaction.currentEntitlements {
    switch result {
    case .verified(let transaction) where transaction.productID == productId:
      return transaction.revocationDate == nil
    case .unverified(let transaction, _) where transaction.productID == productId:
      uncertain = true
    default: break
    }
  }
  // Never overwrite a last confirmed purchase with a verification failure.
  return uncertain ? nil : false
}

// Process only this app's lifetime purchase. Notify the webview to re-read
// currentEntitlements, including after refunds and delayed Ask to Buy approvals.
@_cdecl("opendocs_storekit_observe")
public func opendocs_storekit_observe(_ callback: @escaping @convention(c) () -> Void) {
  if #available(iOS 15.0, macOS 12.0, *) {
    Task {
      for await result in Transaction.updates {
        guard case .verified(let transaction) = result,
              transaction.productID == "app.opendocs.editor.pro.lifetime" else { continue }
        callback()
        await transaction.finish()
      }
    }
  }
}

@_cdecl("opendocs_storekit_product")
public func opendocs_storekit_product(
  _ productIdPtr: UnsafePointer<CChar>?,
  _ ctx: UnsafeMutableRawPointer?,
  _ callback: OpenDocsBillingCallback?
) {
  guard let callback, let productIdPtr else { return }
  let productId = String(cString: productIdPtr)
  Task {
    if #available(iOS 15.0, macOS 12.0, *) {
      do {
        let products = try await Product.products(for: [productId])
        if let product = products.first {
          emitJSON(
            [
              "available": true,
              "displayPrice": product.displayPrice,
              "title": product.displayName,
            ],
            ctx: ctx,
            callback: callback
          )
        } else {
          emitJSON(
            [
              "available": false,
              "message": "스토어에서 상품(\(productId))을 찾을 수 없습니다.",
            ],
            ctx: ctx,
            callback: callback
          )
        }
      } catch {
        emitJSON(
          [
            "available": false,
            "message": error.localizedDescription,
          ],
          ctx: ctx,
          callback: callback
        )
      }
    } else {
      emitJSON(["available": false], ctx: ctx, callback: callback)
    }
  }
}

@_cdecl("opendocs_storekit_check")
public func opendocs_storekit_check(
  _ productIdPtr: UnsafePointer<CChar>?,
  _ ctx: UnsafeMutableRawPointer?,
  _ callback: OpenDocsBillingCallback?
) {
  guard let callback, let productIdPtr else { return }
  let productId = String(cString: productIdPtr)
  Task {
    guard let unlocked = await hasVerifiedEntitlement(for: productId) else {
      emitJSON(["error": "verification"], ctx: ctx, callback: callback)
      return
    }
    emitJSON(["unlocked": unlocked], ctx: ctx, callback: callback)
  }
}

@_cdecl("opendocs_storekit_purchase")
public func opendocs_storekit_purchase(
  _ productIdPtr: UnsafePointer<CChar>?,
  _ ctx: UnsafeMutableRawPointer?,
  _ callback: OpenDocsBillingCallback?
) {
  guard let callback, let productIdPtr else { return }
  let productId = String(cString: productIdPtr)
  Task {
    if #available(iOS 15.0, macOS 12.0, *) {
      do {
        let products = try await Product.products(for: [productId])
        guard let product = products.first else {
          emitJSON(
            [
              "unlocked": false,
              "message": "스토어에서 OpenDocs Pro 상품을 불러오지 못했습니다.",
            ],
            ctx: ctx,
            callback: callback
          )
          return
        }

        let result = try await product.purchase()
        switch result {
        case .success(let verification):
          switch verification {
          case .verified(let transaction):
            guard transaction.productID == productId, transaction.revocationDate == nil else {
              emitJSON(["unlocked": false], ctx: ctx, callback: callback)
              return
            }
            await transaction.finish()
            emitJSON(
              [
                "unlocked": true,
                "message": "OpenDocs Pro가 활성화되었습니다.",
              ],
              ctx: ctx,
              callback: callback
            )
          case .unverified(_, let error):
            emitJSON(
              [
                "unlocked": false,
                "message": "결제 영수증 검증에 실패했습니다: \(error.localizedDescription)",
              ],
              ctx: ctx,
              callback: callback
            )
          }
        case .userCancelled:
          emitJSON(["unlocked": false, "cancelled": true], ctx: ctx, callback: callback)
        case .pending:
          emitJSON(
            [
              "unlocked": false,
              "pending": true,
              "message": "결제 승인을 기다리고 있습니다.",
            ],
            ctx: ctx,
            callback: callback
          )
        @unknown default:
          emitJSON(["unlocked": false], ctx: ctx, callback: callback)
        }
      } catch {
        emitJSON(
          [
            "unlocked": false,
            "message": error.localizedDescription,
          ],
          ctx: ctx,
          callback: callback
        )
      }
    } else {
      emitJSON(
        [
          "unlocked": false,
          "message": "StoreKit 2는 iOS 15 / macOS 12 이상이 필요합니다.",
        ],
        ctx: ctx,
        callback: callback
      )
    }
  }
}

@_cdecl("opendocs_storekit_restore")
public func opendocs_storekit_restore(
  _ productIdPtr: UnsafePointer<CChar>?,
  _ ctx: UnsafeMutableRawPointer?,
  _ callback: OpenDocsBillingCallback?
) {
  guard let callback, let productIdPtr else { return }
  let productId = String(cString: productIdPtr)
  Task {
    if #available(iOS 15.0, macOS 12.0, *) {
      do {
        try await AppStore.sync()
        guard let unlocked = await hasVerifiedEntitlement(for: productId) else {
          emitJSON(["error": "verification"], ctx: ctx, callback: callback)
          return
        }
        emitJSON(
          [
            "unlocked": unlocked,
            "message": unlocked
              ? "이전 OpenDocs Pro 구매 내역을 복원했습니다."
              : "복원할 OpenDocs Pro 구매 내역이 없습니다.",
          ],
          ctx: ctx,
          callback: callback
        )
      } catch {
        emitJSON(["error": error.localizedDescription], ctx: ctx, callback: callback)
      }
    } else {
      emitJSON(["error": "구매 내역을 확인할 수 없습니다."], ctx: ctx, callback: callback)
    }
  }
}
