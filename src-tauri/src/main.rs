#![cfg_attr(
    all(not(debug_assertions), target_os = "windows"),
    windows_subsystem = "windows"
)]

mod config;
mod email_service;
mod pool;

use tauri::State;
use std::fs;
use std::path::PathBuf;
use std::collections::HashMap;
use crate::config::{EmailConfig, Recipient, SendTask, EmailAccount, RecipientData, ContactGroup};
use crate::pool::SendPool;

// Define commands accessible from frontend

#[tauri::command]
async fn load_email_accounts() -> Result<HashMap<String, EmailAccount>, String> {
    let mut path = PathBuf::from("..");
    path.push("config");
    path.push("email_accounts.json");
    
    if !path.exists() {
        // Try current dir config
        path = PathBuf::from("config");
        path.push("email_accounts.json");
    }

    let content = fs::read_to_string(&path)
        .map_err(|e| format!("Failed to read email accounts: {}", e))?;
    
    let accounts: HashMap<String, EmailAccount> = serde_json::from_str(&content)
        .map_err(|e| format!("Failed to parse email accounts: {}", e))?;
    
    Ok(accounts)
}

#[tauri::command]
async fn load_recipients() -> Result<RecipientData, String> {
    let mut path = PathBuf::from("..");
    path.push("data");
    path.push("email_recipients.json");

    if !path.exists() {
        path = PathBuf::from("data");
        path.push("email_recipients.json");
    }

    if !path.exists() {
        return Ok(RecipientData { groups: Vec::new() });
    }

    let content = fs::read_to_string(&path)
        .map_err(|e| format!("Failed to read recipients: {}", e))?;
    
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
                Err("Failed to parse recipients (both new and legacy format)".to_string())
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
async fn save_recipients(data: RecipientData) -> Result<(), String> {
    let mut path = PathBuf::from("..");
    path.push("data");
    
    if !path.exists() {
        path = PathBuf::from("data");
    }
    
    if !path.exists() {
        fs::create_dir_all(&path).map_err(|e| format!("Failed to create data directory: {}", e))?;
    }
    
    path.push("email_recipients.json");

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
            open_log_file
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
