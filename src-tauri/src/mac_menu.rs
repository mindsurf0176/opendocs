use std::collections::HashMap;
use std::path::Path;
use std::sync::Mutex;
use tauri::menu::{Menu, MenuBuilder, MenuItem, PredefinedMenuItem, Submenu, SubmenuBuilder};
use tauri::{AppHandle, Emitter, Manager};

const RECENT_ITEM_PREFIX: &str = "recent-file:";

struct MenuState {
    recent_submenu: Mutex<Option<Submenu<tauri::Wry>>>,
    recent_paths: Mutex<HashMap<String, String>>,
}

pub fn install_menu(app: &AppHandle, recent: &[String]) -> Result<(), String> {
    let app_submenu = SubmenuBuilder::new(app, "OpenDocs")
        .about(None)
        .separator()
        .services()
        .separator()
        .hide()
        .hide_others()
        .show_all()
        .separator()
        .quit()
        .build()
        .map_err(|e| e.to_string())?;

    let recent_submenu = SubmenuBuilder::new(app, "최근 문서")
        .build()
        .map_err(|e| e.to_string())?;

    let open_item = MenuItem::with_id(app, "menu:open", "열기…", true, Some("CmdOrCtrl+O"))
        .map_err(|e| e.to_string())?;
    let save_item = MenuItem::with_id(app, "menu:save", "저장", true, Some("CmdOrCtrl+S"))
        .map_err(|e| e.to_string())?;
    let save_as_item = MenuItem::with_id(app, "menu:save-as", "다른 이름으로 저장…", true, Some("CmdOrCtrl+Shift+S"))
        .map_err(|e| e.to_string())?;
    let batch_item = MenuItem::with_id(app, "menu:batch", "문서 일괄 처리…", true, None::<&str>)
        .map_err(|e| e.to_string())?;
    let ql_item = MenuItem::with_id(app, "menu:quicklook", "Quick Look 미리보기", true, None::<&str>)
        .map_err(|e| e.to_string())?;

    let file_submenu = SubmenuBuilder::new(app, "파일")
        .item(&open_item)
        .item(&recent_submenu)
        .separator()
        .item(&save_item)
        .item(&save_as_item)
        .separator()
        .item(&batch_item)
        .item(&ql_item)
        .separator()
        .close_window()
        .build()
        .map_err(|e| e.to_string())?;

    let edit_submenu = SubmenuBuilder::new(app, "편집")
        .undo()
        .redo()
        .separator()
        .cut()
        .copy()
        .paste()
        .select_all()
        .build()
        .map_err(|e| e.to_string())?;

    let window_submenu = SubmenuBuilder::new(app, "윈도우")
        .minimize()
        .item(&PredefinedMenuItem::fullscreen(app, Some("전체 화면")).map_err(|e| e.to_string())?)
        .build()
        .map_err(|e| e.to_string())?;

    let menu: Menu<tauri::Wry> = MenuBuilder::new(app)
        .item(&app_submenu)
        .item(&file_submenu)
        .item(&edit_submenu)
        .item(&window_submenu)
        .build()
        .map_err(|e| e.to_string())?;

    app.manage(MenuState {
        recent_submenu: Mutex::new(Some(recent_submenu)),
        recent_paths: Mutex::new(HashMap::new()),
    });

    app.set_menu(menu).map_err(|e| e.to_string())?;
    update_recent_submenu(app, recent)?;

    app.on_menu_event(|app, event| {
        let id = event.id().0.as_str();
        if let Some(action) = id.strip_prefix("menu:") {
            let _ = app.emit("opendocs://menu-action", action.to_string());
            return;
        }
        if id == "recent-clear" {
            let _ = app.emit("opendocs://menu-action", "clear-recent".to_string());
            return;
        }
        if id.starts_with(RECENT_ITEM_PREFIX) {
            if let Some(state) = app.try_state::<MenuState>() {
                let path = state
                    .recent_paths
                    .lock()
                    .unwrap_or_else(|e| e.into_inner())
                    .get(id)
                    .cloned();
                if let Some(p) = path {
                    let _ = app.emit("opendocs://open-files", vec![p]);
                }
            }
        }
    });

    Ok(())
}

pub fn update_recent_submenu(app: &AppHandle, paths: &[String]) -> Result<(), String> {
    let Some(state) = app.try_state::<MenuState>() else {
        return Ok(());
    };
    let submenu_guard = state.recent_submenu.lock().unwrap_or_else(|e| e.into_inner());
    let Some(submenu) = submenu_guard.as_ref() else {
        return Ok(());
    };

    while let Ok(items) = submenu.items() {
        if items.is_empty() {
            break;
        }
        for item in items {
            let _ = submenu.remove(&item);
        }
    }

    let mut path_map = HashMap::new();
    let unique: Vec<&String> = {
        let mut seen = std::collections::HashSet::new();
        paths.iter().filter(|p| !p.is_empty() && seen.insert((*p).clone())).take(10).collect()
    };

    if unique.is_empty() {
        let empty = MenuItem::with_id(app, "recent-empty", "최근 문서 없음", false, None::<&str>)
            .map_err(|e| e.to_string())?;
        let _ = submenu.append(&empty);
    } else {
        for (idx, p) in unique.iter().enumerate() {
            let name = Path::new(p)
                .file_name()
                .and_then(|s| s.to_str())
                .unwrap_or(p.as_str());
            let id = format!("{RECENT_ITEM_PREFIX}{idx}");
            let item = MenuItem::with_id(app, id.clone(), name, true, None::<&str>)
                .map_err(|e| e.to_string())?;
            path_map.insert(id, (*p).clone());
            let _ = submenu.append(&item);
        }
        let sep = PredefinedMenuItem::separator(app).map_err(|e| e.to_string())?;
        let clear = MenuItem::with_id(app, "recent-clear", "목록 지우기", true, None::<&str>)
            .map_err(|e| e.to_string())?;
        let _ = submenu.append(&sep);
        let _ = submenu.append(&clear);
    }

    *state.recent_paths.lock().unwrap_or_else(|e| e.into_inner()) = path_map;
    Ok(())
}
