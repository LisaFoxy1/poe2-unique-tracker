use enigo::{
    Direction::{Click, Press, Release},
    Enigo, Key, Keyboard, Settings,
};
use serde::Deserialize;
use sqlx::{
    sqlite::{
        SqliteConnectOptions,
        SqliteJournalMode,
        SqliteSynchronous,
    },
    Connection,
    SqliteConnection,
};
use std::time::Duration;

#[cfg(desktop)]
use tauri::{
    menu::{Menu, MenuItem},
    tray::{MouseButton, TrayIconBuilder, TrayIconEvent},
    Manager,
};

#[cfg(target_os = "windows")]
use windows_sys::Win32::{
    Foundation::CloseHandle,
    System::Threading::{
        OpenProcess, QueryFullProcessImageNameW, PROCESS_QUERY_LIMITED_INFORMATION,
    },
    UI::WindowsAndMessaging::{
        GetForegroundWindow,
        GetWindowThreadProcessId,
        GetWindowTextW,
    },
};

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct SqliteTransactionStatement {
    sql: String,
    #[serde(default)]
    params: Vec<String>,
}

fn send_ctrl_c() -> Result<(), String> {
    if !is_poe2_foreground()? {
    return Err("Path of Exile 2 is not the active window.".to_string());
}
    let mut enigo = Enigo::new(&Settings::default()).map_err(|error| error.to_string())?;

    enigo
        .key(Key::Control, Press)
        .map_err(|error| error.to_string())?;

    let copy_result = enigo.key(Key::Unicode('c'), Click);
    let release_result = enigo.key(Key::Control, Release);

    if let Err(error) = copy_result {
        return Err(error.to_string());
    }

    if let Err(error) = release_result {
        return Err(error.to_string());
    }

    Ok(())
}

#[cfg(target_os = "windows")]
#[tauri::command]
fn get_foreground_process_name() -> Result<String, String> {
    unsafe {
        let hwnd = GetForegroundWindow();

        if hwnd.is_null() {
            return Ok(String::new());
        }

        let mut process_id = 0u32;

        GetWindowThreadProcessId(hwnd, &mut process_id);

        if process_id == 0 {
            return Ok(String::new());
        }

        let process_handle = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, process_id);

        if process_handle.is_null() {
            return Err("Could not open foreground process.".to_string());
        }

        let mut buffer = vec![0u16; 1024];
        let mut size = buffer.len() as u32;

        let success = QueryFullProcessImageNameW(process_handle, 0, buffer.as_mut_ptr(), &mut size);

        CloseHandle(process_handle);

        if success == 0 {
            return Err("Could not read foreground process name.".to_string());
        }

        let path = String::from_utf16_lossy(&buffer[..size as usize]);

        let process_name = std::path::Path::new(&path)
            .file_name()
            .and_then(|name| name.to_str())
            .map(|name| name.to_string())
            .unwrap_or(path);

        Ok(process_name)
    }
}

#[cfg(not(target_os = "windows"))]
fn get_clipboard_sequence_number() -> Result<u32, String> {
    Ok(String::new())
}

#[cfg(target_os = "windows")]
#[tauri::command]
fn is_poe2_foreground() -> Result<bool, String> {
    unsafe {
        let hwnd = GetForegroundWindow();

        if hwnd.is_null() {
            return Ok(false);
        }

        let process_name =
            get_foreground_process_name()?.to_lowercase();

        if !process_name.starts_with("pathofexile")
            || !process_name.ends_with(".exe")
        {
            return Ok(false);
        }

        let mut buffer = vec![0u16; 512];

        let length = GetWindowTextW(
            hwnd,
            buffer.as_mut_ptr(),
            buffer.len() as i32,
        );

        if length <= 0 {
            return Ok(false);
        }

        let title = String::from_utf16_lossy(
            &buffer[..length as usize],
        );

        Ok(
            hwnd == GetForegroundWindow()
                && title.trim().eq_ignore_ascii_case(
                    "Path of Exile 2",
                )
        )
    }
}

#[cfg(not(target_os = "windows"))]
#[tauri::command]
fn is_poe2_foreground() -> Result<bool, String> {
    Ok(false)
}

#[cfg(target_os = "windows")]
#[tauri::command]
fn get_clipboard_sequence_number() -> Result<u32, String> {
    let sequence = unsafe {
        windows_sys::Win32::System::DataExchange::GetClipboardSequenceNumber()
    };

    if sequence == 0 {
        return Err(
            "Could not retrieve clipboard sequence number.".to_string()
        );
    }

    Ok(sequence)
}

#[cfg(not(target_os = "windows"))]
#[tauri::command]
fn get_clipboard_sequence_number() -> Result<u32, String> {
    Err("Clipboard sequence checking is only available on Windows.".to_string())
}

#[tauri::command]
async fn copy_hovered_poe2_item(
    app: tauri::AppHandle,
) -> Result<String, String> {
    tauri::async_runtime::spawn_blocking(move || {
        use tauri_plugin_clipboard_manager::ClipboardExt;

        static LOOKUP_LOCK: std::sync::Mutex<()> =
            std::sync::Mutex::new(());

        let _guard = match LOOKUP_LOCK.try_lock() {
            Ok(guard) => guard,
            Err(_) => return Ok(String::new()),
        };

        if !is_poe2_foreground()? {
            return Ok(String::new());
        }

        let previous_sequence =
            get_clipboard_sequence_number()?;

        send_ctrl_c()?;

        std::thread::sleep(
            Duration::from_millis(300),
        );

        if !is_poe2_foreground()? {
            return Ok(String::new());
        }

        let current_sequence =
            get_clipboard_sequence_number()?;

        if current_sequence == previous_sequence {
            return Ok(String::new());
        }

        let text = app
            .clipboard()
            .read_text()
            .map_err(|error| error.to_string())?;

        if !is_poe2_foreground()?
            || get_clipboard_sequence_number()?
                != current_sequence
        {
            return Ok(String::new());
        }

        if text.len() > 64 * 1024 {
            return Ok(String::new());
        }

        Ok(text)
    })
    .await
    .map_err(|error| error.to_string())?
}

#[tauri::command]
fn restart_tracker_for_release(app: tauri::AppHandle) {
    app.restart();
}

#[tauri::command]
async fn execute_sqlite_transaction(
    app: tauri::AppHandle,
    statements: Vec<SqliteTransactionStatement>,
    commit: bool,
) -> Result<(), String> {
    let database_path = app
        .path()
        .app_config_dir()
        .map_err(|error| error.to_string())?
        .join("poe2-collector.db");

    if !database_path.exists() {
        return Err("PoE 2 Unique Tracker database could not be found.".to_string());
    }

    let options = SqliteConnectOptions::new()
    .filename(database_path)
    .create_if_missing(false)
    .journal_mode(SqliteJournalMode::Wal)
    .synchronous(SqliteSynchronous::Normal)
    .busy_timeout(Duration::from_secs(15));

    let mut connection = SqliteConnection::connect_with(&options)
        .await
        .map_err(|error| error.to_string())?;

    sqlx::query("BEGIN IMMEDIATE")
        .execute(&mut connection)
        .await
        .map_err(|error| error.to_string())?;

    for statement in statements {
       let mut query = sqlx::query(sqlx::AssertSqlSafe(statement.sql));

        for value in statement.params {
            query = query.bind(value);
        }

        if let Err(error) = query.execute(&mut connection).await {
            let _ = sqlx::query("ROLLBACK").execute(&mut connection).await;

            return Err(error.to_string());
        }
    }

    if commit {
        sqlx::query("COMMIT")
            .execute(&mut connection)
            .await
            .map_err(|error| error.to_string())?;
    } else {
        sqlx::query("ROLLBACK")
            .execute(&mut connection)
            .await
            .map_err(|error| error.to_string())?;
    }

    Ok(())
}

#[derive(serde::Serialize, serde::Deserialize)]
struct BackupFolderApproval {
    selected_path: std::path::PathBuf,
    canonical_path: std::path::PathBuf,
}

fn backup_approval_path(
    app: &tauri::AppHandle,
) -> Result<std::path::PathBuf, String> {
    Ok(
        app.path()
            .app_config_dir()
            .map_err(|error| error.to_string())?
            .join("approved-backup-folder.json"),
    )
}

fn read_backup_approval(
    app: &tauri::AppHandle,
) -> Result<Option<BackupFolderApproval>, String> {
    match std::fs::read(backup_approval_path(app)?) {
        Ok(bytes) => {
            serde_json::from_slice(&bytes)
                .map(Some)
                .map_err(|error| error.to_string())
        }
        Err(error)
            if error.kind() == std::io::ErrorKind::NotFound =>
        {
            Ok(None)
        }
        Err(error) => Err(error.to_string()),
    }
}

#[tauri::command]
async fn choose_tracker_backup_folder(
    app: tauri::AppHandle,
) -> Result<Option<String>, String> {
    use tauri_plugin_dialog::DialogExt;

    let selected = app
        .dialog()
        .file()
        .set_title("Choose PoE 2 Tracker Backup Folder")
        .blocking_pick_folder();

    let Some(selected) = selected else {
        return Ok(None);
    };

    let selected_path = selected
        .into_path()
        .map_err(|error| error.to_string())?;

    let canonical_path = selected_path
        .canonicalize()
        .map_err(|error| error.to_string())?;

    if !canonical_path.is_dir() {
        return Err(
            "The selected backup folder is invalid."
                .to_string(),
        );
    }

    let approval = BackupFolderApproval {
        selected_path,
        canonical_path,
    };

    let settings_path = backup_approval_path(&app)?;

    if let Some(parent) = settings_path.parent() {
        std::fs::create_dir_all(parent)
            .map_err(|error| error.to_string())?;
    }

    let settings_bytes = serde_json::to_vec(&approval)
        .map_err(|error| error.to_string())?;

    std::fs::write(settings_path, settings_bytes)
        .map_err(|error| error.to_string())?;

    Ok(Some(
        approval.selected_path
            .to_string_lossy()
            .to_string(),
    ))
}

#[tauri::command]
fn get_approved_backup_folder(
    app: tauri::AppHandle,
) -> Result<Option<String>, String> {
    let Some(approval) = read_backup_approval(&app)? else {
        return Ok(None);
    };

    match approval.selected_path.canonicalize() {
        Ok(path)
            if path == approval.canonical_path
                && path.is_dir() =>
        {
            Ok(Some(
                approval.selected_path
                    .to_string_lossy()
                    .to_string(),
            ))
        }
        _ => Ok(None),
    }
}

#[tauri::command]
fn write_tracker_backup(
    app: tauri::AppHandle,
    directory: String,
    file_name: String,
    bytes: Vec<u8>,
) -> Result<String, String> {
    use std::io::Write;

    if bytes.len() > 64 * 1024 * 1024 {
    return Err(
        "The backup exceeds the 64 MB size limit."
            .to_string(),
    );
}

    let directory_path =
        std::path::PathBuf::from(directory);

    if !directory_path.is_absolute() {
        return Err(
            "The backup folder must be an absolute path."
                .to_string(),
        );
    }

    if !directory_path.is_dir() {
        return Err(
            "The selected backup folder is no longer available."
                .to_string(),
        );
    }

        let approved = read_backup_approval(&app)?
        .ok_or_else(|| {
            "Please choose your backup folder again in Settings."
                .to_string()
        })?;

    let requested_folder = directory_path
        .canonicalize()
        .map_err(|error| error.to_string())?;

    if requested_folder != approved.canonical_path {
        return Err(
            "The requested backup folder is not approved."
                .to_string(),
        );
    }

    let valid_filename = file_name
        .strip_prefix("PoE2-Tracker-Backup-")
        .and_then(|name| name.strip_suffix(".xlsx"))
        .map(|stamp| {
            stamp.len() == 17
                && stamp.bytes().enumerate().all(
                    |(index, byte)| {
                        if matches!(index, 4 | 7 | 10) {
                            byte == b'-'
                        } else {
                            byte.is_ascii_digit()
                        }
                    },
                )
        })
        .unwrap_or(false);

    if !valid_filename {
        return Err(
            "The backup filename is invalid."
                .to_string(),
        );
    }

    if !bytes.starts_with(b"PK\x03\x04") {
        return Err(
            "The backup does not have a valid Excel archive header."
                .to_string(),
        );
    }

    let target_path =
    requested_folder.join(&file_name);

    let mut file = std::fs::OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(&target_path)
        .map_err(|error| {
            if error.kind()
                == std::io::ErrorKind::AlreadyExists
            {
                "A backup with this filename already exists."
                    .to_string()
            } else {
                format!(
                    "Could not create the local backup: {}",
                    error
                )
            }
        })?;

    file.write_all(&bytes)
        .and_then(|_| file.sync_all())
        .map_err(|error| {
            format!(
                "Could not save the local backup: {}",
                error
            )
        })?;

    Ok(
    directory_path
        .join(file_name)
        .to_string_lossy()
        .to_string(),
)
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let mut builder =
        tauri::Builder::default().plugin(tauri_plugin_updater::Builder::new().build());

    #[cfg(desktop)]
    {
        // Keep PoE 2 Unique Tracker to a single running instance. This avoids
        // duplicate SQLite writers and duplicate global-hotkey registration.
        builder = builder.plugin(tauri_plugin_single_instance::init(|app, _args, _cwd| {
            if let Some(window) = app.get_webview_window("main") {
                let _ = window.show();
                let _ = window.unminimize();
                let _ = window.set_focus();
            }
        }));
    }

    builder
        .setup(|app| {
    #[cfg(desktop)]
    {
        app.handle()
            .plugin(tauri_plugin_global_shortcut::Builder::new().build())?;

        let open_tracker = MenuItem::with_id(
            app,
            "open_tracker",
            "Open tracker",
            true,
            None::<&str>,
        )?;

        let exit_application = MenuItem::with_id(
            app,
            "exit_application",
            "Exit Application",
            true,
            None::<&str>,
        )?;

        let tray_menu = Menu::with_items(
            app,
            &[&open_tracker, &exit_application],
        )?;

        TrayIconBuilder::new()
            .icon(
                app.default_window_icon()
                    .expect("PoE 2 Unique Tracker icon is missing")
                    .clone(),
            )
            .tooltip("PoE 2 Unique Tracker")
            .menu(&tray_menu)
            .show_menu_on_left_click(false)
            .on_tray_icon_event(|tray, event| {
                if let TrayIconEvent::DoubleClick {
                    button: MouseButton::Left,
                    ..
                } = event {
                    if let Some(window) =
                        tray.app_handle().get_webview_window("main")
                    {
                        let _ = window.show();
                        let _ = window.unminimize();
                        let _ = window.set_focus();
                    }
                }
            })
            .on_menu_event(|app, event| match event.id.as_ref() {
                "open_tracker" => {
                    if let Some(window) =
                        app.get_webview_window("main")
                    {
                        let _ = window.show();
                        let _ = window.unminimize();
                        let _ = window.set_focus();
                    }
                }
                "exit_application" => {
                    app.exit(0);
                }
                _ => {}
            })
            .build(app)?;
    }

    Ok(())
})

.on_window_event(|window, event| {
    if window.label() != "main" {
        return;
    }

    if let tauri::WindowEvent::CloseRequested { api, .. } = event {
        api.prevent_close();

        if let Err(error) = window.hide() {
            eprintln!("Could not hide tracker window: {}", error);
        }
    }
})
.plugin(tauri_plugin_clipboard_manager::init())
.plugin(tauri_plugin_http::init())
.plugin(tauri_plugin_fs::init())
.plugin(tauri_plugin_sql::Builder::new().build())
.plugin(tauri_plugin_dialog::init())
.plugin(tauri_plugin_opener::init())
.invoke_handler(tauri::generate_handler![
    copy_hovered_poe2_item,
    get_foreground_process_name,
    is_poe2_foreground,
    restart_tracker_for_release,
    execute_sqlite_transaction,
    write_tracker_backup,
    choose_tracker_backup_folder,
    get_approved_backup_folder
])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
