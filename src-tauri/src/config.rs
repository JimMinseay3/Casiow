use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct EmailAccount {
    #[serde(alias = "SMTP_SERVER")]
    pub smtp_server: String,
    #[serde(alias = "SMTP_PORT")]
    pub smtp_port: u16,
    #[serde(alias = "SENDER")]
    pub sender: String,
    #[serde(alias = "PASSWORD")]
    pub password: String,
    #[serde(alias = "SENDER_NAME")]
    pub sender_name: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct EmailConfig {
    pub smtp_server: String,
    pub smtp_port: u16,
    pub sender: String,
    pub password: String,
    pub sender_name: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Recipient {
    pub email: String,
    pub title: String,
    pub content: String,
    pub last_used: Option<String>,
    pub group_name: Option<String>,
    pub name: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ContactGroup {
    pub name: String,
    pub recipients: Vec<Recipient>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct RecipientData {
    pub groups: Vec<ContactGroup>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SendTask {
    pub id: String,
    pub recipient: Recipient,
    pub attachments: Vec<String>,
    pub status: String, // pending, sending, completed, failed
    pub error: Option<String>,
    pub start_time: Option<String>,
    pub end_time: Option<String>,
}
