//! macOS HTML printing uses an isolated, non-visible WebKit window. `window.print()`
//! on the app's preview iframe does not reliably start a print operation in WKWebView.
use std::cell::{Cell, RefCell};
use std::ffi::c_void;
use std::fs::File;
use std::io::Read;
use std::path::PathBuf;
use std::time::Duration;

use block2::{DynBlock, RcBlock};
use objc2::rc::Retained;
use objc2::runtime::{AnyObject, Bool, ProtocolObject};
use objc2::{define_class, msg_send, sel, DefinedClass, MainThreadMarker, MainThreadOnly};
use objc2_app_kit::{
    NSBackingStoreType, NSPaperOrientation, NSPrintAllPages, NSPrintFirstPage, NSPrintInfo,
    NSPrintJobSavingURL, NSPrintLastPage, NSPrintOperation, NSPrintSaveJob, NSPrintScalingFactor,
    NSPrintingPaginationMode, NSWindow, NSWindowStyleMask,
};
use objc2_foundation::{
    NSCopying, NSError, NSNumber, NSObject, NSObjectProtocol, NSPoint, NSRect, NSSize, NSString,
    NSURL,
};
use objc2_web_kit::{
    WKContentRuleList, WKContentRuleListStore, WKNavigation, WKNavigationAction,
    WKNavigationActionPolicy, WKNavigationDelegate, WKWebView, WKWebViewConfiguration,
    WKWebsiteDataStore,
};
use tokio::sync::{oneshot, Mutex, MutexGuard};

type PrintResult = Result<(), String>;

// AppKit permits one current print operation. A job keeps the guard even if its
// IPC request times out while AppKit is still finishing the operation.
static PRINT_QUEUE: Mutex<()> = Mutex::const_new(());

const MAX_HTML_BYTES: usize = 24 * 1024 * 1024;
const MAX_PDF_BYTES: u64 = 96 * 1024 * 1024;
const MAX_PAGES: usize = 300;
const TIMEOUT: Duration = Duration::from_secs(35);
const CSP: &str = "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; base-uri 'none'; form-action 'none'\">";
// Separate from the HTML's CSP, including for resource hints and malformed markup.
const RESOURCE_RULES: &str = r#"[
    {"trigger":{"url-filter":"^[a-z][a-z0-9+.-]*:"},"action":{"type":"block"}},
    {"trigger":{"url-filter":"^about:blank$"},"action":{"type":"ignore-previous-rules"}},
    {"trigger":{"url-filter":"^data:"},"action":{"type":"ignore-previous-rules"}}
]"#;

#[derive(Clone, Copy)]
struct Paper {
    width: f64,
    height: f64,
    margin: f64,
}

struct Job {
    _queue_guard: MutexGuard<'static, ()>,
    dir: std::sync::Arc<tempfile::TempDir>,
    path: PathBuf,
    paper: Paper,
    pending_html: RefCell<Option<String>>,
    window: RefCell<Option<Retained<NSWindow>>>,
    store: RefCell<Option<Retained<WKContentRuleListStore>>>,
    sender: RefCell<Option<oneshot::Sender<PrintResult>>>,
    opening_blank: Cell<bool>,
    printing: Cell<bool>,
}

thread_local! {
    // WebKit's navigation delegate is weak. Retain one job until completion or a timeout.
    static ACTIVE: RefCell<Option<Retained<PrintDelegate>>> = const { RefCell::new(None) };
}

define_class!(
    #[unsafe(super(NSObject))]
    #[thread_kind = MainThreadOnly]
    #[ivars = Job]
    struct PrintDelegate;

    unsafe impl NSObjectProtocol for PrintDelegate {}

    unsafe impl WKNavigationDelegate for PrintDelegate {
        #[unsafe(method(webView:decidePolicyForNavigationAction:decisionHandler:))]
        fn policy(
            &self,
            _view: &WKWebView,
            action: &WKNavigationAction,
            decision: &DynBlock<dyn Fn(WKNavigationActionPolicy)>,
        ) {
            let is_main = unsafe { action.targetFrame().is_some_and(|frame| frame.isMainFrame()) };
            let is_blank = unsafe { action.request() }
                .URL()
                .and_then(|url| url.absoluteString())
                .is_some_and(|url| url.to_string() == "about:blank");
            let allowed = is_main && is_blank && self.ivars().opening_blank.replace(false);
            decision.call((if allowed { WKNavigationActionPolicy::Allow } else { WKNavigationActionPolicy::Cancel },));
        }

        #[unsafe(method(webView:didFinishNavigation:))]
        fn ready(&self, _view: &WKWebView, _navigation: Option<&WKNavigation>) {
            let path = self.ivars().path.clone();
            dispatch2::DispatchQueue::main().exec_async(move || {
                if let Some(job) = active_job(&path) {
                    let view = job.ivars().window.borrow().as_ref()
                        .and_then(|window| window.contentView())
                        .and_then(|view| view.downcast::<WKWebView>().ok());
                    if let Some(view) = view { job.print(&view); }
                }
            });
        }

        #[unsafe(method(webView:didFailProvisionalNavigation:withError:))]
        fn failed_loading(&self, _view: &WKWebView, _navigation: Option<&WKNavigation>, _error: &NSError) {
            self.finish(Err("인쇄 문서를 불러오지 못했습니다.".into()));
        }

        #[unsafe(method(webView:didFailNavigation:withError:))]
        fn failed_navigation(&self, _view: &WKWebView, _navigation: Option<&WKNavigation>, _error: &NSError) {
            self.finish(Err("인쇄 문서를 불러오지 못했습니다.".into()));
        }

        #[unsafe(method(webViewWebContentProcessDidTerminate:))]
        fn process_exited(&self, _view: &WKWebView) {
            self.finish(Err("인쇄 문서의 렌더링이 중단되었습니다.".into()));
        }
    }

    impl PrintDelegate {
        #[unsafe(method(opendocsPrintDidRun:success:contextInfo:))]
        fn print_finished(&self, operation: &NSPrintOperation, success: Bool, _context: *mut c_void) {
            self.ivars().printing.set(false);
            let sheets = operation.pageRange().length;
            let result = if sheets > MAX_PAGES {
                Err("인쇄할 수 있는 페이지 수를 초과했습니다.".into())
            } else if success.as_bool() && sheets > 0 {
                Ok(())
            } else {
                Err("인쇄용 PDF를 만들지 못했습니다.".into())
            };
            // The AppKit callback can run synchronously inside WebKit's navigation
            // callback. Release the delegate and window only once those frames exit.
            let path = self.ivars().path.clone();
            dispatch2::DispatchQueue::main().exec_async(move || {
                if let Some(job) = active_job(&path) {
                    job.finish(result);
                }
            });
        }
    }
);

impl PrintDelegate {
    fn begin(mtm: MainThreadMarker, job: Job) {
        let this = mtm.alloc::<Self>().set_ivars(job);
        let delegate: Retained<Self> = unsafe { msg_send![super(this), init] };
        if ACTIVE.with(|active| active.borrow().is_some()) {
            delegate.finish(Err("다른 인쇄 작업을 준비 중입니다.".into()));
            return;
        }
        ACTIVE.with(|active| *active.borrow_mut() = Some(delegate.clone()));
        let rules_dir = delegate.ivars().dir.path().join("rules");
        let url = NSURL::fileURLWithPath_isDirectory(
            &NSString::from_str(&rules_dir.to_string_lossy()),
            true,
        );
        let Some(store) = (unsafe { WKContentRuleListStore::storeWithURL(Some(&url), mtm) }) else {
            delegate.finish(Err("안전한 인쇄 환경을 준비하지 못했습니다.".into()));
            return;
        };
        *delegate.ivars().store.borrow_mut() = Some(store.clone());
        // Avoid retaining the whole job in WebKit's asynchronous block after a timeout.
        let job_path = delegate.ivars().path.clone();
        let rules_ready = RcBlock::new(move |rules: *mut WKContentRuleList, _: *mut NSError| {
            let Some(delegate) = active_job(&job_path) else {
                return;
            };
            if let Some(rules) = unsafe { rules.as_ref() } {
                delegate.load(rules);
            } else {
                delegate.finish(Err("인쇄 문서의 외부 연결을 차단하지 못했습니다.".into()));
            }
        });
        unsafe {
            store.compileContentRuleListForIdentifier_encodedContentRuleList_completionHandler(
                Some(&NSString::from_str("OpenDocsOfflinePrint")),
                Some(&NSString::from_str(RESOURCE_RULES)),
                Some(&rules_ready),
            );
        }
    }

    fn load(&self, rules: &WKContentRuleList) {
        let mtm = self.mtm();
        let Some(html) = self.ivars().pending_html.borrow_mut().take() else {
            return;
        };
        let Paper { width, height, .. } = self.ivars().paper;
        let frame = NSRect::new(
            NSPoint::new(0.0, 0.0),
            NSSize::new(width * 4.0 / 3.0, height * 4.0 / 3.0),
        );
        // This view has no Tauri message bridge, no shared website data, and no JavaScript.
        let (view, window) = unsafe {
            let config = WKWebViewConfiguration::new(mtm);
            config.setWebsiteDataStore(&WKWebsiteDataStore::nonPersistentDataStore(mtm));
            config
                .defaultWebpagePreferences()
                .setAllowsContentJavaScript(false);
            config.userContentController().addContentRuleList(rules);
            let view = WKWebView::initWithFrame_configuration(mtm.alloc(), frame, &config);
            let window = NSWindow::initWithContentRect_styleMask_backing_defer(
                mtm.alloc(),
                frame,
                NSWindowStyleMask::Titled,
                NSBackingStoreType::Buffered,
                false,
            );
            // Rust retains this window until the print callback completes.
            window.setReleasedWhenClosed(false);
            view.setNavigationDelegate(Some(ProtocolObject::from_ref(self)));
            (view, window)
        };
        window.setContentView(Some(&view));
        *self.ivars().window.borrow_mut() = Some(window);
        let did_load = unsafe {
            view.loadHTMLString_baseURL(&NSString::from_str(&html), None)
                .is_some()
        };
        if !did_load {
            self.finish(Err("인쇄 문서를 불러오지 못했습니다.".into()));
        }
    }

    fn print(&self, view: &WKWebView) {
        if self.ivars().printing.replace(true) {
            return;
        }
        let Some(window) = self.ivars().window.borrow().clone() else {
            self.ivars().printing.set(false);
            self.finish(Err("인쇄 창을 준비하지 못했습니다.".into()));
            return;
        };
        let Paper {
            width,
            height,
            margin,
        } = self.ivars().paper;
        let info = NSPrintInfo::sharedPrintInfo().copy();
        info.setOrientation(if width > height {
            NSPaperOrientation::Landscape
        } else {
            NSPaperOrientation::Portrait
        });
        info.setPaperSize(NSSize::new(width, height));
        info.setTopMargin(margin);
        info.setBottomMargin(margin);
        info.setLeftMargin(margin);
        info.setRightMargin(margin);
        info.setHorizontallyCentered(false);
        info.setVerticallyCentered(false);
        info.setHorizontalPagination(NSPrintingPaginationMode::Fit);
        info.setVerticalPagination(NSPrintingPaginationMode::Automatic);

        // Always save to the job's own private directory, never to a path from IPC.
        unsafe {
            info.setJobDisposition(NSPrintSaveJob);
            let output =
                NSURL::fileURLWithPath(&NSString::from_str(&self.ivars().path.to_string_lossy()));
            let attrs = info.dictionary();
            for (key, value) in [
                (NSPrintJobSavingURL, &*output as &AnyObject),
                (NSPrintScalingFactor, &*NSNumber::numberWithDouble(1.0)),
                (NSPrintAllPages, &*NSNumber::numberWithBool(false)),
                (NSPrintFirstPage, &*NSNumber::numberWithUnsignedInteger(1)),
                (
                    NSPrintLastPage,
                    &*NSNumber::numberWithUnsignedInteger(MAX_PAGES + 1),
                ),
            ] {
                attrs.setObject_forKey(value, ProtocolObject::from_ref(key));
            }

            let operation = view.printOperationWithPrintInfo(&info);
            operation.setShowsPrintPanel(false);
            operation.setShowsProgressPanel(false);
            // WebKit sets up the actual page geometry in the window-modal path.
            // Calling runOperation directly can see placeholder 1×1 rects instead.
            operation.runOperationModalForWindow_delegate_didRunSelector_contextInfo(
                &window,
                Some(self),
                Some(sel!(opendocsPrintDidRun:success:contextInfo:)),
                std::ptr::null_mut(),
            );
        }
    }

    fn finish(&self, result: PrintResult) {
        if let Some(sender) = self.ivars().sender.borrow_mut().take() {
            let _ = sender.send(result);
        }
        // AppKit may call back into the app while printing. Leave the view retained
        // until that operation completes, even if the request timed out.
        if self.ivars().printing.get() {
            return;
        }
        if let Some(window) = self.ivars().window.borrow_mut().take() {
            if let Some(view) = window
                .contentView()
                .and_then(|view| view.downcast::<WKWebView>().ok())
            {
                unsafe {
                    view.setNavigationDelegate(None);
                    view.stopLoading();
                }
            }
            window.setContentView(None);
        }
        ACTIVE.with(|active| {
            let mut active = active.borrow_mut();
            if active
                .as_deref()
                .is_some_and(|delegate| std::ptr::eq(delegate, self))
            {
                active.take();
            }
        });
    }
}

fn active_job(path: &std::path::Path) -> Option<Retained<PrintDelegate>> {
    ACTIVE.with(|active| {
        active
            .borrow()
            .as_ref()
            .filter(|job| job.ivars().path == path)
            .cloned()
    })
}

fn isolate_html(html: String) -> String {
    // The CSP must be the first token in the head, not after user-provided markup.
    // A generated standalone document starts with this doctype, which we retain.
    let lower = html.get(..15).unwrap_or_default();
    let content = if lower.eq_ignore_ascii_case("<!doctype html>") {
        &html[15..]
    } else {
        &html
    };
    format!("<!doctype html><meta charset=\"utf-8\">{CSP}{content}")
}

fn validate_paper(width: f64, height: f64, margin: f64) -> Result<Paper, String> {
    if !(72.0..=2_000.0).contains(&width)
        || !(72.0..=2_000.0).contains(&height)
        || !margin.is_finite()
        || margin < 0.0
        || margin * 2.0 + 24.0 > width.min(height)
    {
        return Err("인쇄할 용지 크기 또는 여백이 유효하지 않습니다.".into());
    }
    Ok(Paper {
        width,
        height,
        margin,
    })
}

pub async fn render(
    app: tauri::AppHandle,
    html: String,
    width: f64,
    height: f64,
    margin: f64,
) -> Result<Vec<u8>, String> {
    if html.is_empty() || html.len() > MAX_HTML_BYTES {
        return Err("인쇄할 문서 크기가 허용 범위를 벗어났습니다.".into());
    }
    let paper = validate_paper(width, height, margin)?;
    let queue_guard = tokio::time::timeout(TIMEOUT, PRINT_QUEUE.lock())
        .await
        .map_err(|_| "다른 인쇄 작업이 끝나기를 기다리는 중 시간이 초과되었습니다.")?;
    let dir = tempfile::Builder::new()
        .prefix("opendocs-print-")
        .tempdir()
        .map_err(|_| "인쇄 작업을 준비하지 못했습니다.")?;
    let path = dir.path().join("print.pdf");
    // The IPC task keeps the temporary directory alive through the file read.
    let dir = std::sync::Arc::new(dir);
    let (sender, receiver) = oneshot::channel();
    let job_dir = dir.clone();
    let job_path = path.clone();
    let html = isolate_html(html);
    app.run_on_main_thread(move || {
        if let Some(mtm) = MainThreadMarker::new() {
            PrintDelegate::begin(
                mtm,
                Job {
                    _queue_guard: queue_guard,
                    dir: job_dir,
                    path: job_path,
                    paper,
                    pending_html: RefCell::new(Some(html)),
                    window: RefCell::new(None),
                    store: RefCell::new(None),
                    sender: RefCell::new(Some(sender)),
                    opening_blank: Cell::new(true),
                    printing: Cell::new(false),
                },
            );
        }
    })
    .map_err(|_| "인쇄 작업을 시작하지 못했습니다.")?;

    match tokio::time::timeout(TIMEOUT, receiver).await {
        Ok(Ok(done)) => done?,
        Ok(Err(_)) => return Err("인쇄 작업이 중단되었습니다.".into()),
        Err(_) => {
            let _ = app.run_on_main_thread(move || {
                if let Some(job) = active_job(&path) {
                    job.finish(Err("인쇄 작업 시간이 초과되었습니다.".into()));
                }
            });
            return Err("인쇄 작업 시간이 초과되었습니다.".into());
        }
    }
    tauri::async_runtime::spawn_blocking(move || {
        let _directory = dir;
        let file = File::open(path).map_err(|_| "인쇄용 PDF를 읽지 못했습니다.")?;
        let mut bytes = Vec::new();
        file.take(MAX_PDF_BYTES + 1)
            .read_to_end(&mut bytes)
            .map_err(|_| "인쇄용 PDF를 읽지 못했습니다.")?;
        if bytes.len() as u64 > MAX_PDF_BYTES || !bytes.starts_with(b"%PDF-") {
            return Err("인쇄용 PDF 크기 또는 형식이 유효하지 않습니다.".into());
        }
        Ok(bytes)
    })
    .await
    .map_err(|_| "인쇄용 PDF를 읽지 못했습니다.")?
}
