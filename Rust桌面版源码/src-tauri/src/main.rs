#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
use base64::{engine::general_purpose::STANDARD, Engine};

#[tauri::command]
async fn save_workbook(data: String) -> Result<bool, String> {
    let bytes = STANDARD.decode(data).map_err(|_| "Excel 数据无法读取".to_string())?;
    let file = rfd::AsyncFileDialog::new()
        .set_title("保存账龄表")
        .set_file_name("应收账款账龄表.xlsx")
        .add_filter("Excel 工作簿", &["xlsx"])
        .save_file().await;
    match file {
        Some(file) => {
            std::fs::write(file.path(), bytes).map_err(|e| format!("保存失败：{}", e))?;
            Ok(true)
        }
        None => Ok(false),
    }
}
fn main() {
    tauri::Builder::default()
        .invoke_handler(tauri::generate_handler![save_workbook])
        .run(tauri::generate_context!())
        .expect("启动应用失败");
}
