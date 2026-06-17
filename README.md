# 仓管智能体

部门硬件资产管理看板 — 基于 Flask + Excel 的轻量级设备借用/归还管理系统。

## 功能

- **设备看板**：展示 4 类 77 台设备的在库/借出/维护状态，支持分类筛选、状态筛选和关键词搜索
- **借用申请**：多设备批量借用，填写借用人、联系电话、客户、用途等信息
- **审批流程**：管理端查看、审批借用申请，通过后设备标记为借出
- **归还登记**：选择归还设备、上传归还照片，设备自动恢复在库状态
- **设备维修**：标记设备进入维修状态，记录维修信息，维修完成后可恢复
- **设备增删**：支持添加新设备和删除已有设备（借出中的设备不可删除）
- **借用记录**：独立的借用/归还记录页面，支持按时间、状态筛选
- **消息通知**：审批通过后通过飞书/友空间群机器人通知借用人（可插拔架构）
- **活动日志**：所有借用、归还、维修操作自动记录到 Excel 日志

## 技术栈

- **后端**：Python 3.10+ / Flask / openpyxl
- **前端**：原生 HTML + CSS + JavaScript（无框架）
- **数据源**：Excel (.xlsx)，直接读写，无需数据库
- **生产部署**：waitress WSGI 服务器 / Nginx 反向代理

## 项目结构

```
warehouse-agent/
├── server.py              # Flask 后端（API + 通知模块）
├── index.html             # 主页面
├── app.js                 # 前端逻辑
├── styles.css             # 样式
├── records.html           # 借用记录页
├── records.js             # 记录页逻辑
├── records.css            # 记录页样式
├── requirements.txt       # Python 依赖
├── warehouse.service      # Linux systemd 服务配置
├── nginx_warehouse.conf   # Nginx 反向代理配置
├── 启动.bat               # Windows 开发模式启动
├── 启动-生产.bat           # Windows 生产模式启动
├── data/
│   └── (四、部门硬件资产管理).xlsx
├── uploads/               # 归还照片上传目录
└── docs/
    ├── deploy_guide.html  # 云服务器部署指南
    └── 仓管智能体使用说明书.docx
```

## 快速开始

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 开发模式启动（热重载）
FLASK_DEBUG=1 python server.py

# 3. 生产模式启动（waitress）
python server.py
```

启动后访问 http://localhost:5000

Windows 用户也可以直接双击 `启动.bat`（开发模式）或 `启动-生产.bat`（生产模式）。

## 环境变量

| 变量名 | 默认值 | 说明 |
| --- | --- | --- |
| `HOST` | `0.0.0.0` | 监听地址 |
| `PORT` | `5000` | 监听端口 |
| `FLASK_DEBUG` | `0` | 设为 `1` 启用开发模式 |
| `NOTIFY_CHANNEL` | `feishu` | 通知渠道：`feishu` / `youspace` / `none` |
| `FEISHU_WEBHOOK_URL` | - | 飞书群机器人 Webhook 地址 |
| `YOUSPACE_WEBHOOK_URL` | - | 友空间群机器人 Webhook 地址 |

## 部署

详见 [docs/deploy_guide.html](docs/deploy_guide.html)，包含云服务器部署的完整步骤（Python 环境、systemd 服务、Nginx 反向代理、防火墙配置、HTTPS 证书）。

## 浏览器兼容

建议使用最新版 Chrome、Edge 或其他现代浏览器。
