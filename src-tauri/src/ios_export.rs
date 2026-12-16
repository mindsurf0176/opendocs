//! Fill a temporary file before presenting Files, rather than writing into the exported copy.
use std::cell::RefCell;
use std::path::{Component, Path};

use objc2::rc::Retained;
use objc2::runtime::ProtocolObject;
use objc2::{define_class, msg_send, DefinedClass, MainThreadMarker, MainThreadOnly};
use objc2_foundation::{NSArray, NSObject, NSObjectProtocol, NSString, NSURL};
use objc2_ui_kit::{UIDocumentPickerDelegate, UIDocumentPickerViewController, UIViewController};
use tokio::sync::oneshot;

type Outcome = Result<Option<String>, String>;

pub async fn update_original(
    webview: tauri::Webview,
    request: tauri::ipc::Request<'_>,
) -> Result<bool, String> {
    use std::ffi::{c_char, c_void, CString};
    use tauri::ipc::InvokeBody;
    type Sender = oneshot::Sender<i32>;
    extern "C" {
        fn opendocs_choose_original(
            presenter: *mut c_void,
            name: *const c_char,
            expected: *const c_char,
            bytes: *const u8,
            length: usize,
            context: *mut c_void,
            completion: extern "C" fn(*mut c_void, i32),
        );
    }
    extern "C" fn finish(context: *mut c_void, result: i32) {
        // The Swift delegate owns this one-shot sender until cancellation or completion.
        let sender = unsafe { Box::from_raw(context.cast::<Sender>()) };
        let _ = sender.send(result);
    }
    let header = |key: &str| {
        request
            .headers()
            .get(key)
            .and_then(|value| CString::new(value.as_bytes()).ok())
            .ok_or("원본의 파일 정보를 확인하지 못했습니다.")
    };
    let name = header("x-opendocs-name")?;
    let hash = header("x-opendocs-sha256")?;
    if hash.as_bytes().len() != 64
        || !hash.as_bytes().iter().all(u8::is_ascii_hexdigit)
        || name.as_bytes().len() > 2048
    {
        return Err("원본 정보가 올바르지 않습니다.".into());
    }
    let bytes = match request.body() {
        InvokeBody::Raw(data) if data.len() <= 64 * 1024 * 1024 => data.clone(),
        _ => return Err("원본을 안전하게 교체할 수 없습니다. 사본으로 저장하세요.".into()),
    };
    let (sender, receiver) = oneshot::channel::<i32>();
    webview
        .with_webview(move |view| {
            let presenter = view.view_controller();
            if presenter.is_null() || MainThreadMarker::new().is_none() {
                return;
            }
            unsafe {
                opendocs_choose_original(
                    presenter.cast(),
                    name.as_ptr(),
                    hash.as_ptr(),
                    bytes.as_ptr(),
                    bytes.len(),
                    Box::into_raw(Box::new(sender)).cast(),
                    finish,
                );
            }
        })
        .map_err(|_| "파일 선택기를 열 수 없습니다.")?;
    match receiver.await {
        Ok(0) => Ok(false),
        Ok(1) => Ok(true),
        Ok(2) => Err("열었을 때와 내용이 다릅니다. 원본을 보호하려면 사본으로 저장하세요.".into()),
        Ok(4) => Err("파일 이름이 다릅니다. 처음 열었던 원본을 선택하세요.".into()),
        Ok(5) => Err(
            "기록 후 내용을 확인하지 못했습니다. 파일 앱에서 확인하고 사본을 저장하세요.".into(),
        ),
        _ => Err("원본에 쓸 수 없습니다. 쓰기 권한을 확인하거나 사본으로 저장하세요.".into()),
    }
}

struct ExportJob {
    _dir: tempfile::TempDir,
    sender: RefCell<Option<oneshot::Sender<Outcome>>>,
}

thread_local! {
    static ACTIVE_EXPORT: RefCell<Option<Retained<ExportDelegate>>> = const { RefCell::new(None) };
}

define_class!(
    #[unsafe(super(NSObject))]
    #[thread_kind = MainThreadOnly]
    #[ivars = ExportJob]
    struct ExportDelegate;

    unsafe impl NSObjectProtocol for ExportDelegate {}

    unsafe impl UIDocumentPickerDelegate for ExportDelegate {
        #[unsafe(method(documentPicker:didPickDocumentsAtURLs:))]
        fn picked(&self, picker: &UIDocumentPickerViewController, urls: &NSArray<NSURL>) {
            let name = urls
                .firstObject()
                .and_then(|url| url.lastPathComponent())
                .map(|name| name.to_string());
            self.finish(picker, name);
        }

        #[unsafe(method(documentPickerWasCancelled:))]
        fn cancelled(&self, picker: &UIDocumentPickerViewController) {
            self.finish(picker, None);
        }
    }
);

impl ExportDelegate {
    fn finish(&self, picker: &UIDocumentPickerViewController, name: Option<String>) {
        let keep_alive = ACTIVE_EXPORT.with(|active| active.borrow_mut().take());
        picker.setDelegate(None);
        if let Some(sender) = self.ivars().sender.borrow_mut().take() {
            let _ = sender.send(Ok(name));
        }
        drop(keep_alive);
    }
}

pub async fn save(webview: tauri::Webview, name: String, bytes: Vec<u8>) -> Outcome {
    if name.is_empty()
        || name.contains(['/', '\\', '\0'])
        || !matches!(
            Path::new(&name).components().collect::<Vec<_>>().as_slice(),
            [Component::Normal(_)]
        )
    {
        return Err("저장할 파일 이름이 올바르지 않습니다.".into());
    }
    let (dir, file) = tauri::async_runtime::spawn_blocking(move || {
        let dir = tempfile::Builder::new()
            .prefix("opendocs-export-")
            .tempdir()?;
        let file = dir.path().join(name);
        std::fs::write(&file, bytes)?;
        Ok::<_, std::io::Error>((dir, file))
    })
    .await
    .map_err(|_| "저장할 복사본을 준비하지 못했습니다.")?
    .map_err(|_| "저장할 복사본을 준비하지 못했습니다.")?;
    let (sender, receiver) = oneshot::channel();
    webview
        .with_webview(move |webview| {
            let Some(mtm) = MainThreadMarker::new() else {
                return;
            };
            // Tauri supplies the live controller on the main thread.
            let Some(presenter) = (unsafe {
                webview
                    .view_controller()
                    .cast::<UIViewController>()
                    .as_ref()
            }) else {
                return;
            };
            if presenter.presentedViewController().is_some()
                || ACTIVE_EXPORT.with(|active| active.borrow().is_some())
            {
                let _ = sender.send(Err(
                    "열려 있는 파일 선택기를 닫은 뒤 다시 저장해 주세요.".into()
                ));
                return;
            }
            let url = NSURL::fileURLWithPath(&NSString::from_str(&file.to_string_lossy()));
            let urls = NSArray::from_retained_slice(&[url]);
            let picker = UIDocumentPickerViewController::initForExportingURLs_asCopy(
                mtm.alloc(),
                &urls,
                true,
            );
            let delegate: Retained<ExportDelegate> = unsafe {
                msg_send![
                    super(mtm.alloc::<ExportDelegate>().set_ivars(ExportJob {
                        _dir: dir,
                        sender: RefCell::new(Some(sender))
                    })),
                    init
                ]
            };
            picker.setDelegate(Some(ProtocolObject::from_ref(&*delegate)));
            ACTIVE_EXPORT.with(|active| *active.borrow_mut() = Some(delegate));
            presenter.presentViewController_animated_completion(&picker, true, None);
        })
        .map_err(|_| "파일 저장 창을 열지 못했습니다.")?;
    receiver
        .await
        .map_err(|_| "파일 저장 창을 열지 못했습니다.".into())
        .and_then(|result| result)
}
