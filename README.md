# Casiow - 现代邮件发送与任务管理系统

Casiow 是一款基于 Tauri + Vue 3 + Rust 构建的现代桌面邮件发送系统。它不仅支持高效的批量邮件发送，还提供了完善的任务队列管理和详细的任务日志系统。

## 🚀 技术栈

- **前端**: Vue 3 + Vite + Tailwind CSS (构建高性能、现代化的 UI)
- **后端**: Rust + Tauri (提供原生的桌面系统性能和安全性)
- **邮件服务**: 基于 Rust 的 `lettre` 库，支持异步发送
- **日志系统**: 自动生成的每日合并日志系统，支持直接查看发送详情

## ✨ 主要功能

- **任务队列管理**: 支持多任务异步发送，实时显示任务进度、状态及错误信息。
- **联系人管理**: 支持分组管理，便捷的收件人选择。
- **智能日志系统**:
  - 自动创建 `SendReport` 文件夹记录日志。
  - **每日合并**: 同一天的所有发送任务将合并记录在同一个日志文件中。
  - **详细记录**: 包括任务 ID、起止时间、状态、分组名、收件人姓名及邮箱、主题、附件列表等。
  - **快速访问**: 任务列表中可直接点击按钮打开对应的日志文件。
- **现代化 UI**:
  - 可折叠的任务详情展示。
  - 系统原生右下角任务完成通知。
  - 响应式设计的收件人列表选择框。
- **附件识别**: 自动识别 PDF、图片、Office 文档等附件类型，确保在移动端显示正确。

## 📂 项目结构

```text
Casiow/
├── src/                # 前端代码 (Vue 3 + TypeScript)
│   ├── App.vue         # 主界面组件
│   └── main.ts         # 前端入口
├── src-tauri/          # 后端代码 (Rust)
│   ├── src/
│   │   ├── main.rs     # Tauri 入口及命令定义
│   │   ├── pool.rs     # 任务池与日志写入逻辑
│   │   ├── config.rs   # 配置与数据模型定义
│   │   └── email_service.rs # 邮件发送核心逻辑
│   └── tauri.conf.json # Tauri 配置文件
├── data/               # 数据存储 (收件人、账号等 JSON)
├── SendReport/         # 自动生成的发送任务日志
└── package.json        # 项目依赖与脚本
```

## 🛠️ 开发与构建

### 准备工作
确保已安装：
1. [Node.js](https://nodejs.org/)
2. [Rust 编译环境](https://www.rust-lang.org/learn/get-started)
3. [Tauri 相关依赖](https://tauri.app/v1/guides/getting-started/prerequisites)

### 运行开发服务器
```bash
npm run tauri dev
```

### 构建正式版本
```bash
npm run tauri build
```

## 📜 许可证

本项目由开发团队维护，仅供内部使用或参考。
