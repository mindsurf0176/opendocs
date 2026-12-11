package app.opendocs.editor

import android.os.Bundle
import android.webkit.WebView
import androidx.activity.enableEdgeToEdge

class MainActivity : TauriActivity() {
  private var playBillingBridge: PlayBillingBridge? = null

  override fun onCreate(savedInstanceState: Bundle?) {
    enableEdgeToEdge()
    super.onCreate(savedInstanceState)
  }

  override fun onWebViewCreate(webView: WebView) {
    super.onWebViewCreate(webView)
    val bridge = PlayBillingBridge(this, webView)
    playBillingBridge = bridge
    webView.addJavascriptInterface(bridge, "OpenDocsAndroidBilling")
  }

  override fun onDestroy() {
    playBillingBridge?.destroy()
    playBillingBridge = null
    super.onDestroy()
  }
}
