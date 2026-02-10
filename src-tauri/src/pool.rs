use tokio::sync::mpsc;
use tokio::sync::Mutex;
use std::sync::Arc;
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
                // Update status to sending
                {
                    let mut tasks = tasks_clone.lock().await;
                    if let Some(task) = tasks.iter_mut().find(|t| t.id == req.task_id) {
                        task.status = "sending".to_string();
                    }
                }

                let sender = EmailSender::new(req.config);
                let result = sender.send(&req.recipient, &req.attachments).await;

                // Update status based on result
                {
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
                    }
                }
                
                // Rate limiting logic could go here
                tokio::time::sleep(tokio::time::Duration::from_secs(2)).await;
            }
        });

        Self {
            sender: tx,
            tasks,
        }
    }

    pub async fn add_task(&self, config: EmailConfig, recipient: Recipient, attachments: Vec<String>) -> String {
        let task_id = uuid::Uuid::new_v4().to_string();
        let task = SendTask {
            id: task_id.clone(),
            recipient: recipient.clone(),
            attachments: attachments.clone(),
            status: "pending".to_string(),
            error: None,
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
