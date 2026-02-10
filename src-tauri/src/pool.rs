use tokio::sync::mpsc;
use tokio::sync::Mutex;
use std::sync::Arc;
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::PathBuf;
use chrono::Local;
use crate::config::{EmailConfig, Recipient, SendTask};
use crate::email_service::EmailSender;

pub struct SendPool {
    sender: mpsc::Sender<SendTaskRequest>,
    pub tasks: Arc<Mutex<Vec<SendTask>>>,
}

struct SendTaskRequest {
    config: EmailConfig,
    recipient: Recipient,
    attachments: Vec<String>,
    task_id: String,
}

impl SendPool {
    pub fn new() -> Self {
        let (tx, mut rx) = mpsc::channel::<SendTaskRequest>(100);
        let tasks: Arc<Mutex<Vec<SendTask>>> = Arc::new(Mutex::new(Vec::new()));
        let tasks_clone = tasks.clone();

        tokio::spawn(async move {
            while let Some(req) = rx.recv().await {
                let start_time = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
                
                // Update status to sending and set start_time
                {
                    let mut tasks = tasks_clone.lock().await;
                    if let Some(task) = tasks.iter_mut().find(|t| t.id == req.task_id) {
                        task.status = "sending".to_string();
                        task.start_time = Some(start_time.clone());
                    }
                }

                let sender = EmailSender::new(req.config);
                let result = sender.send(&req.recipient, &req.attachments).await;
                let end_time = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();

                // Update status based on result and set end_time
                let final_task = {
                    let mut tasks = tasks_clone.lock().await;
                    if let Some(task) = tasks.iter_mut().find(|t| t.id == req.task_id) {
                        match result {
                            Ok(_) => {
                                task.status = "completed".to_string();
                            }
                            Err(e) => {
                                task.status = "failed".to_string();
                                task.error = Some(e);
                            }
                        }
                        task.end_time = Some(end_time.clone());
                        Some(task.clone())
                    } else {
                        None
                    }
                };

                // Write report to SendReport folder
                if let Some(task) = final_task {
                    let _ = Self::write_report(&task);
                }
                
                // Rate limiting logic
                tokio::time::sleep(tokio::time::Duration::from_secs(2)).await;
            }
        });

        Self {
            sender: tx,
            tasks,
        }
    }

    fn write_report(task: &SendTask) -> Result<(), String> {
        let mut path = PathBuf::from("SendReport");
        
        // If we are running from src-tauri, the SendReport should be in the parent dir
        if !path.exists() && fs::metadata("src").is_err() {
            let mut parent_path = PathBuf::from("..");
            parent_path.push("SendReport");
            path = parent_path;
        }
        
        if !path.exists() {
            fs::create_dir_all(&path).map_err(|e| format!("Failed to create SendReport directory: {}", e))?;
        }

        let filename = format!("{}.log", Local::now().format("%Y%m%d"));
        path.push(filename);

        let report = format!(
            "--------------------------------------------------\n\
             时间: {}\n\
             任务 ID: {}\n\
             状态: {}\n\
             开始时间: {}\n\
             结束时间: {}\n\
             收件人列表:\n\
             - 分组: {}\n\
             - 姓名: {}\n\
             - 邮箱: {}\n\
             主题: {}\n\
             附件列表:\n{}\n\
             错误信息: {}\n\n",
            Local::now().format("%H:%M:%S"),
            task.id,
            task.status,
            task.start_time.as_deref().unwrap_or("未知"),
            task.end_time.as_deref().unwrap_or("未知"),
            task.recipient.group_name.as_deref().unwrap_or("未分组"),
            task.recipient.name.as_deref().unwrap_or("无"),
            task.recipient.email,
            task.recipient.title, // Actually subject in this context
            if task.attachments.is_empty() { 
                "  - 无".to_string() 
            } else { 
                task.attachments.iter().map(|a| format!("  - {}", a)).collect::<Vec<_>>().join("\n") 
            },
            task.error.as_deref().unwrap_or("无")
        );

        let mut file = OpenOptions::new()
            .create(true)
            .append(true)
            .open(path)
            .map_err(|e| format!("Failed to open/create report file: {}", e))?;

        file.write_all(report.as_bytes())
            .map_err(|e| format!("Failed to write to report file: {}", e))?;
            
        Ok(())
    }

    pub async fn add_task(&self, config: EmailConfig, recipient: Recipient, attachments: Vec<String>) -> String {
        let task_id = uuid::Uuid::new_v4().to_string();
        let task = SendTask {
            id: task_id.clone(),
            recipient: recipient.clone(),
            attachments: attachments.clone(),
            status: "pending".to_string(),
            error: None,
            start_time: None,
            end_time: None,
        };

        {
            let mut tasks = self.tasks.lock().await;
            tasks.push(task);
        }

        let req = SendTaskRequest {
            config,
            recipient,
            attachments,
            task_id: task_id.clone(),
        };

        let _ = self.sender.send(req).await;
        task_id
    }

    pub async fn get_tasks(&self) -> Vec<SendTask> {
        let tasks = self.tasks.lock().await;
        tasks.clone()
    }
}
