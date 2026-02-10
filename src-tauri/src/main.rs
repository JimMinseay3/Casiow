#![cfg_attr(
    all(not(debug_assertions), target_os = "windows"),
    windows_subsystem = "windows"
)]

mod config;
mod email_service;
mod pool;

use tauri::{State, Manager};
use std::fs;
use std::path::{Path, PathBuf};
use std::collections::HashMap;
use tauri::api::dialog::blocking::FileDialogBuilder;

fn get_data_dir(app: &tauri::AppHandle) -> PathBuf {
    app.path_resolver()
        .app_data_dir()
        .unwrap_or_else(|| PathBuf::from("data"))
}

fn ensure_file_exists(app: &tauri::AppHandle, filename: &str, resource_path: &str) -> PathBuf {
    let data_dir = get_data_dir(app);
    if !data_dir.exists() {
        let _ = fs::create_dir_all(&data_dir);
    }
    
    let dest_path = data_dir.join(filename);
    
    if !dest_path.exists() {
        // Try to copy from resources
        if let Some(res_path) = app.path_resolver().resolve_resource(resource_path) {
            if res_path.exists() {
                let _ = fs::copy(res_path, &dest_path);
            }
        }
    }
    
    // If it still doesn't exist, check current dir or parent (for dev)
    if !dest_path.exists() {
        // Try multiple locations for dev mode
        let locations = vec![
            PathBuf::from(filename),
            PathBuf::from("..").join(filename),
            PathBuf::from("src-tauri").join(filename),
            PathBuf::from("..").join("src-tauri").join(filename),
            PathBuf::from("data").join(filename),
            PathBuf::from("..").join("data").join(filename),
        ];

        for loc in locations {
            if loc.exists() && loc.is_file() {
                // If found in dev location, copy it to app data dir for future use
                let _ = fs::copy(&loc, &dest_path);
                return dest_path;
            }
        }
    }
    
    dest_path
}
use crate::config::{EmailConfig, Recipient, SendTask, EmailAccount, RecipientData, ContactGroup};
use crate::pool::SendPool;

// Define commands accessible from frontend

#[tauri::command]
async fn load_email_accounts(app: tauri::AppHandle) -> Result<HashMap<String, EmailAccount>, String> {
    let path = ensure_file_exists(&app, "email_accounts.json", "bundled-data/email_accounts.json");
    
    if !path.exists() {
        return Err("未找到 email_accounts.json 配置文件".to_string());
    }

    let content = fs::read_to_string(&path)
        .map_err(|e| format!("无法读取账号配置 ({}): {}", path.display(), e))?;
    
    let accounts: HashMap<String, EmailAccount> = serde_json::from_str(&content)
        .map_err(|e| format!("解析账号配置失败: {}", e))?;
    
    Ok(accounts)
}

#[tauri::command]
async fn load_recipients(app: tauri::AppHandle) -> Result<RecipientData, String> {
    let path = ensure_file_exists(&app, "email_recipients.json", "bundled-data/data/email_recipients.json");

    if !path.exists() {
        return Ok(RecipientData { groups: Vec::new() });
    }

    let content = fs::read_to_string(&path)
        .map_err(|e| format!("无法读取联系人数据 ({}): {}", path.display(), e))?;
    
    // Try to parse as the new structure (Vec<ContactGroup>)
    match serde_json::from_str::<RecipientData>(&content) {
        Ok(data) => Ok(data),
        Err(_) => {
            // Fallback: Try to parse as legacy structure (HashMap<String, Vec<Recipient>>)
            #[derive(serde::Deserialize)]
            struct LegacyData {
                groups: HashMap<String, Vec<Recipient>>,
            }
            
            if let Ok(legacy) = serde_json::from_str::<LegacyData>(&content) {
                let mut groups = Vec::new();
                for (name, recipients) in legacy.groups {
                    groups.push(ContactGroup { name, recipients });
                }
                Ok(RecipientData { groups })
            } else {
                Err("联系人数据格式不正确".to_string())
            }
        }
    }
}

#[tauri::command]
async fn send_email(
    pool: State<'_, SendPool>,
    config: EmailConfig,
    recipient: Recipient,
    attachments: Vec<String>,
) -> Result<String, String> {
    let id = pool.add_task(config, recipient, attachments).await;
    Ok(id)
}

#[tauri::command]
async fn get_tasks(pool: State<'_, SendPool>) -> Result<Vec<SendTask>, String> {
    Ok(pool.get_tasks().await)
}

#[tauri::command]
async fn save_recipients(app: tauri::AppHandle, data: RecipientData) -> Result<(), String> {
    let data_dir = get_data_dir(&app);
    if !data_dir.exists() {
        fs::create_dir_all(&data_dir).map_err(|e| format!("Failed to create data directory: {}", e))?;
    }
    
    let path = data_dir.join("email_recipients.json");

    let content = serde_json::to_string_pretty(&data)
        .map_err(|e| format!("Failed to serialize recipients: {}", e))?;
    
    fs::write(&path, content)
        .map_err(|e| format!("Failed to write recipients file: {}", e))?;
    
    Ok(())
}

#[tauri::command]
async fn open_log_file(date: String) -> Result<(), String> {
    let mut path = PathBuf::from("SendReport");
    
    // Check if we are running from src-tauri
    if !path.exists() && fs::metadata("src").is_err() {
        let mut parent_path = PathBuf::from("..");
        parent_path.push("SendReport");
        path = parent_path;
    }
    
    path.push(format!("{}.log", date));
    
    if !path.exists() {
        return Err("日志文件不存在".to_string());
    }

    #[cfg(target_os = "windows")]
    {
        use std::process::Command;
        Command::new("notepad")
            .arg(&path)
            .spawn()
            .map_err(|e| format!("无法打开日志文件: {}", e))?;
    }
    
    #[cfg(not(target_os = "windows"))]
    {
        // For other OS, we could use 'open' or 'xdg-open'
        return Err("当前操作系统暂不支持直接打开日志".to_string());
    }
    
    Ok(())
}

#[tauri::command]
async fn import_email_accounts(app: tauri::AppHandle) -> Result<HashMap<String, EmailAccount>, String> {
    let file_path = FileDialogBuilder::new()
        .add_filter("JSON", &["json"])
        .set_title("选择邮箱账号配置文件")
        .pick_file();

    if let Some(path) = file_path {
        let content = fs::read_to_string(&path)
            .map_err(|e| format!("无法读取文件: {}", e))?;
        
        let accounts: HashMap<String, EmailAccount> = serde_json::from_str(&content)
            .map_err(|e| format!("解析账号配置失败，请确保格式正确: {}", e))?;
        
        // Save to app data dir
        let data_dir = get_data_dir(&app);
        if !data_dir.exists() {
            let _ = fs::create_dir_all(&data_dir);
        }
        let dest_path = data_dir.join("email_accounts.json");
        fs::write(&dest_path, &content)
            .map_err(|e| format!("保存账号配置失败: {}", e))?;
        
        Ok(accounts)
    } else {
        Err("取消导入".to_string())
    }
}

#[tauri::command]
async fn import_recipients(app: tauri::AppHandle) -> Result<RecipientData, String> {
    let file_path = FileDialogBuilder::new()
        .add_filter("JSON", &["json"])
        .set_title("选择联系人数据文件")
        .pick_file();

    if let Some(path) = file_path {
        let content = fs::read_to_string(&path)
            .map_err(|e| format!("无法读取文件: {}", e))?;
        
        // Try parsing to validate
        let data: RecipientData = match serde_json::from_str::<RecipientData>(&content) {
            Ok(d) => d,
            Err(_) => {
                // Try legacy format
                #[derive(serde::Deserialize)]
                struct LegacyData {
                    groups: HashMap<String, Vec<Recipient>>,
                }
                let legacy = serde_json::from_str::<LegacyData>(&content)
                    .map_err(|e| format!("解析联系人失败，请确保格式正确: {}", e))?;
                
                let mut groups = Vec::new();
                for (name, recipients) in legacy.groups {
                    groups.push(ContactGroup { name, recipients });
                }
                RecipientData { groups }
            }
        };

        // Save to app data dir
        let data_dir = get_data_dir(&app);
        if !data_dir.exists() {
            let _ = fs::create_dir_all(&data_dir);
        }
        let dest_path = data_dir.join("email_recipients.json");
        let content_to_save = serde_json::to_string_pretty(&data)
            .map_err(|e| format!("序列化失败: {}", e))?;
        
        fs::write(&dest_path, content_to_save)
            .map_err(|e| format!("保存联系人数据失败: {}", e))?;
        
        Ok(data)
    } else {
        Err("取消导入".to_string())
    }
}

#[tokio::main]
async fn main() {
    tauri::Builder::default()
        .manage(SendPool::new())
        .invoke_handler(tauri::generate_handler![
            send_email, 
            get_tasks,
            load_email_accounts,
            load_recipients,
            save_recipients,
            open_log_file,
            import_email_accounts,
            import_recipients
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
