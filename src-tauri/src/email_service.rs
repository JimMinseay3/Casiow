use lettre::{
    transport::smtp::authentication::Credentials,
    transport::smtp::client::{Tls, TlsParameters},
    AsyncSmtpTransport, AsyncTransport, Message, Tokio1Executor,
};
use std::path::Path;
use std::fs;
use crate::config::{EmailConfig, Recipient};

pub struct EmailSender {
    config: EmailConfig,
}

impl EmailSender {
    pub fn new(config: EmailConfig) -> Self {
        Self { config }
    }

    pub async fn send(&self, recipient: &Recipient, attachments: &[String]) -> Result<(), String> {
        let creds = Credentials::new(self.config.sender.clone(), self.config.password.clone());

        let tls_parameters = TlsParameters::builder(self.config.smtp_server.clone())
            .dangerous_accept_invalid_certs(true)
            .dangerous_accept_invalid_hostnames(true)
            .build()
            .map_err(|e| e.to_string())?;

        // Determine TLS and Port strategy
        let mailer = if self.config.smtp_port == 465 {
             AsyncSmtpTransport::<Tokio1Executor>::relay(&self.config.smtp_server)
                .map_err(|e| e.to_string())?
                .credentials(creds)
                .port(self.config.smtp_port)
                .tls(Tls::Wrapper(tls_parameters))
                .build()
        } else {
             AsyncSmtpTransport::<Tokio1Executor>::relay(&self.config.smtp_server)
                .map_err(|e| e.to_string())?
                .credentials(creds)
                .port(self.config.smtp_port)
                .tls(Tls::Opportunistic(tls_parameters))
                .build()
        };

        let builder = Message::builder()
            .from(format!("{} <{}>", self.config.sender_name, self.config.sender).parse().map_err(|e: lettre::address::AddressError| e.to_string())?)
            .to(format!("{} <{}>", recipient.email, recipient.email).parse().map_err(|e: lettre::address::AddressError| e.to_string())?)
            .subject(&recipient.title);

        let mut multipart = lettre::message::MultiPart::mixed()
            .singlepart(lettre::message::SinglePart::html(recipient.content.clone()));

        for path_str in attachments {
            let path = Path::new(path_str);
            if path.exists() {
                let filename = path.file_name().unwrap_or_default().to_string_lossy().to_string();
                let body = fs::read(path).map_err(|e| e.to_string())?;
                
                let content_type = if filename.to_lowercase().ends_with(".pdf") {
                    "application/pdf"
                } else if filename.to_lowercase().ends_with(".png") {
                    "image/png"
                } else if filename.to_lowercase().ends_with(".jpg") || filename.to_lowercase().ends_with(".jpeg") {
                    "image/jpeg"
                } else if filename.to_lowercase().ends_with(".xlsx") {
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                } else if filename.to_lowercase().ends_with(".docx") {
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                } else {
                    "application/octet-stream"
                };

                let attachment = lettre::message::Attachment::new(filename)
                    .body(body, lettre::message::header::ContentType::parse(content_type).unwrap());
                multipart = multipart.singlepart(lettre::message::SinglePart::from(attachment));
            }
        }

        let email = builder.multipart(multipart).map_err(|e| e.to_string())?;

        match mailer.send(email).await {
            Ok(_) => Ok(()),
            Err(e) => Err(e.to_string()),
        }
    }
}
