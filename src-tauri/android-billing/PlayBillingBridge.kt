package app.opendocs.editor

import android.app.Activity
import android.webkit.JavascriptInterface
import android.webkit.WebView
import com.android.billingclient.api.AcknowledgePurchaseParams
import com.android.billingclient.api.BillingClient
import com.android.billingclient.api.BillingClientStateListener
import com.android.billingclient.api.BillingFlowParams
import com.android.billingclient.api.BillingResult
import com.android.billingclient.api.PendingPurchasesParams
import com.android.billingclient.api.ProductDetails
import com.android.billingclient.api.Purchase
import com.android.billingclient.api.PurchasesUpdatedListener
import com.android.billingclient.api.QueryProductDetailsParams
import com.android.billingclient.api.QueryPurchasesParams
import org.json.JSONObject

class PlayBillingBridge(
  private val activity: Activity,
  private val webView: WebView,
) : PurchasesUpdatedListener {
  private var pendingPurchaseCallbackId: String? = null
  private var pendingPurchaseProductId: String? = null

  private val billingClient: BillingClient = BillingClient.newBuilder(activity)
    .setListener(this)
    .enablePendingPurchases(
      PendingPurchasesParams.newBuilder()
        .enableOneTimeProducts()
        .build()
    )
    .build()

  private fun resolveJs(callbackId: String, payload: JSONObject) {
    val encoded = JSONObject.quote(payload.toString())
    webView.post {
      webView.evaluateJavascript(
        "window.__OPENDOCS_ANDROID_BILLING_RESOLVE__ && window.__OPENDOCS_ANDROID_BILLING_RESOLVE__('$callbackId', $encoded);",
        null,
      )
    }
  }

  private fun withConnectedClient(
    callbackId: String,
    fallbackPayload: JSONObject,
    onReady: () -> Unit,
  ) {
    if (billingClient.isReady) {
      onReady()
      return
    }
    billingClient.startConnection(object : BillingClientStateListener {
      override fun onBillingSetupFinished(result: BillingResult) {
        if (result.responseCode == BillingClient.BillingResponseCode.OK) {
          onReady()
        } else {
          fallbackPayload.put("message", "Google Play 결제 연결 실패(${result.responseCode}): ${result.debugMessage}")
          resolveJs(callbackId, fallbackPayload)
        }
      }

      override fun onBillingServiceDisconnected() {
        // Reconnect lazily on the next billing call.
      }
    })
  }

  private fun queryProduct(
    productId: String,
    onResult: (BillingResult, ProductDetails?) -> Unit,
  ) {
    val product = QueryProductDetailsParams.Product.newBuilder()
      .setProductId(productId)
      .setProductType(BillingClient.ProductType.INAPP)
      .build()
    val params = QueryProductDetailsParams.newBuilder()
      .setProductList(listOf(product))
      .build()
    billingClient.queryProductDetailsAsync(params) { result, detailsResult ->
      onResult(result, detailsResult.productDetailsList.firstOrNull())
    }
  }

  private fun acknowledgeIfNeeded(purchase: Purchase, onDone: () -> Unit) {
    if (purchase.isAcknowledged) {
      onDone()
      return
    }
    val params = AcknowledgePurchaseParams.newBuilder()
      .setPurchaseToken(purchase.purchaseToken)
      .build()
    billingClient.acknowledgePurchase(params) { _ ->
      onDone()
    }
  }

  private fun checkInAppPurchases(
    productId: String,
    onResult: (unlocked: Boolean, message: String?) -> Unit,
  ) {
    val params = QueryPurchasesParams.newBuilder()
      .setProductType(BillingClient.ProductType.INAPP)
      .build()
    billingClient.queryPurchasesAsync(params) { result, purchases ->
      if (result.responseCode != BillingClient.BillingResponseCode.OK) {
        onResult(false, "구매 내역 조회 실패(${result.responseCode})")
        return@queryPurchasesAsync
      }
      val match = purchases.firstOrNull { p ->
        p.products.contains(productId) && p.purchaseState == Purchase.PurchaseState.PURCHASED
      }
      if (match != null) {
        acknowledgeIfNeeded(match) {
          onResult(true, null)
        }
      } else {
        onResult(false, null)
      }
    }
  }

  @JavascriptInterface
  fun getProductInfo(callbackId: String, productId: String) {
    val fallback = JSONObject().put("available", false)
    withConnectedClient(callbackId, fallback) {
      queryProduct(productId) { result, details ->
        val out = JSONObject()
        if (result.responseCode == BillingClient.BillingResponseCode.OK && details != null) {
          out.put("available", true)
          out.put("title", details.name)
          details.oneTimePurchaseOfferDetails?.formattedPrice?.let {
            out.put("displayPrice", it)
          }
        } else {
          out.put("available", false)
          out.put("message", "Google Play 상품을 불러오지 못했습니다.")
        }
        resolveJs(callbackId, out)
      }
    }
  }

  @JavascriptInterface
  fun checkEntitlement(callbackId: String, productId: String) {
    withConnectedClient(callbackId, JSONObject()) {
      checkInAppPurchases(productId) { unlocked, error ->
        val out = JSONObject()
        if (error == null) out.put("unlocked", unlocked) else out.put("message", error)
        resolveJs(callbackId, out)
      }
    }
  }

  @JavascriptInterface
  fun restorePurchases(callbackId: String, productId: String) {
    withConnectedClient(callbackId, JSONObject()) {
      checkInAppPurchases(productId) { unlocked, errMsg ->
        val out = JSONObject()
        if (errMsg == null) out.put("unlocked", unlocked)
        if (!unlocked) {
          out.put("message", errMsg ?: "복원할 Google Play Pro 구매 내역이 없습니다.")
        }
        resolveJs(callbackId, out)
      }
    }
  }

  @JavascriptInterface
  fun purchasePro(callbackId: String, productId: String) {
    val fallback = JSONObject().put("unlocked", false)
    withConnectedClient(callbackId, fallback) {
      queryProduct(productId) { result, details ->
        if (result.responseCode != BillingClient.BillingResponseCode.OK || details == null) {
          resolveJs(
            callbackId,
            JSONObject()
              .put("unlocked", false)
              .put("message", "Google Play 상품을 찾을 수 없습니다. 스토어 등록 상태를 확인해 주세요."),
          )
          return@queryProduct
        }
        val productParams = BillingFlowParams.ProductDetailsParams.newBuilder()
          .setProductDetails(details)
          .build()
        val flowParams = BillingFlowParams.newBuilder()
          .setProductDetailsParamsList(listOf(productParams))
          .build()
        pendingPurchaseCallbackId = callbackId
        pendingPurchaseProductId = productId
        activity.runOnUiThread {
          val launchResult = billingClient.launchBillingFlow(activity, flowParams)
          if (launchResult.responseCode != BillingClient.BillingResponseCode.OK) {
            pendingPurchaseCallbackId = null
            pendingPurchaseProductId = null
            resolveJs(
              callbackId,
              JSONObject()
                .put("unlocked", false)
                .put("message", "결제 창을 열지 못했습니다(${launchResult.responseCode})."),
            )
          }
        }
      }
    }
  }

  override fun onPurchasesUpdated(result: BillingResult, purchases: MutableList<Purchase>?) {
    val callbackId = pendingPurchaseCallbackId ?: return
    val productId = pendingPurchaseProductId
    pendingPurchaseCallbackId = null
    pendingPurchaseProductId = null

    when (result.responseCode) {
      BillingClient.BillingResponseCode.OK -> {
        val match = purchases?.firstOrNull { p ->
          (productId == null || p.products.contains(productId)) &&
            p.purchaseState == Purchase.PurchaseState.PURCHASED
        }
        if (match != null) {
          acknowledgeIfNeeded(match) {
            resolveJs(callbackId, JSONObject().put("unlocked", true))
          }
        } else {
          resolveJs(
            callbackId,
            JSONObject()
              .put("unlocked", false)
              .put("pending", purchases?.any { productId != null && it.products.contains(productId) && it.purchaseState == Purchase.PurchaseState.PENDING } == true)
              .put("message", "결제가 대기 중입니다. 잠시 후 구매 복원을 눌러 주세요."),
          )
        }
      }
      BillingClient.BillingResponseCode.USER_CANCELED -> {
        resolveJs(
          callbackId,
          JSONObject().put("unlocked", false).put("cancelled", true),
        )
      }
      BillingClient.BillingResponseCode.ITEM_ALREADY_OWNED -> {
        resolveJs(callbackId, JSONObject().put("unlocked", true))
      }
      else -> {
        resolveJs(
          callbackId,
          JSONObject()
            .put("unlocked", false)
            .put("message", "결제가 완료되지 않았습니다(${result.responseCode}): ${result.debugMessage}"),
        )
      }
    }
  }

  fun destroy() {
    if (billingClient.isReady) {
      billingClient.endConnection()
    }
  }
}
