fn main() {
    tauri_build::try_build(
        tauri_build::Attributes::new().app_manifest(
            tauri_build::AppManifest::new().commands(&[
                "send_ctrl_c",
                "get_foreground_process_name",
                "is_poe2_foreground",
                "get_clipboard_sequence_number",
                "restart_tracker_for_release",
                "execute_sqlite_transaction",
                "write_tracker_backup",
                "choose_tracker_backup_folder",
                "get_approved_backup_folder",
            ]),
        ),
    )
    .expect("Failed to build tracker application");
}