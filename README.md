# fxt-飞书财务助手

集成开票录入、发票回填、收款匹配与周报生成功能，基于飞书多维表格统一管理财务数据。

## 功能列表

| 功能 | 说明 | 触发关键词 |
|------|------|------------|
| **开票录入** | 录入开票申请，写入飞书表格，生成Word申请表 | 「开票」「我要开票」 |
| **发票回填** | 上传发票PDF，自动匹配并回填发票号码 | 「发票」「录入发票」+文件路径 |
| **收款匹配** | 录入收款明细，自动匹配开票记录并更新剩余未收金额 | 「收款」「录入收款」+Excel路径 |
| **周报生成** | 从飞书表格读取数据，生成Excel周报并写入飞书仪表盘 | 「周报」「生成周报」 |
| **对比表生成** | 生成开票收款同比环比对比表 | 「对比表」「生成对比表」 |
| **数据备份** | 下载飞书开票表和收款表到本地Excel | 「备份」「导出数据」 |

---

## 新手配置指南

首次使用需要完成以下配置，预计耗时 **15-20 分钟**。

### 第一步：安装 Python 依赖

打开命令行（CMD 或 PowerShell），进入项目目录：

```bash
cd C:\Users\你的用户名\Desktop\fxt-财务智能助手
pip install -r requirements.txt
```

---

### 第二步：创建飞书应用（获取 App ID 和 App Secret）

1. 浏览器打开 [飞书开放平台](https://open.feishu.cn/app)
2. 点击 **「创建企业自建应用」**，填写应用名称（如：`fxt-财务助手`）
3. 创建后，左侧菜单进入 **「凭证与基础信息」**
4. 复制 **App ID** 和 **App Secret**（点击"查看"后复制）

> 📌 这就是配置项 `{你的飞书AppID}` 和 `{你的飞书AppSecret}`

5. 左侧菜单进入 **「权限管理」**，搜索并添加以下权限：
   - `bitable:app` — 多维表格读写权限
6. 点击右上角 **「创建版本」** 并发布应用

---

### 第三步：获取多维表格 Token 和 Table ID

1. 打开你要使用的飞书多维表格
2. 查看浏览器地址栏，URL 格式如下：

   ```
   https://base.feishu.cn/base/XXXXXX?table=tblXXX
   ```

   - **`XXXXXX`** → 就是 **App Token**（即配置项 `{你的多维表格Token}`）
   - **`tblXXX`** → 就是 **Table ID**（每个数据表都有一个独立的 Table ID）

3. 点击左下角不同的数据表，URL 中的 `table=` 参数会变化，记录每个表对应的 Table ID：

   | 数据表 | 配置位置 | 说明 |
   |--------|---------|------|
   | 开票明细表 | `config/field_mapping.yaml` → `invoice.table_id` | 存储开票记录 |
   | 收款明细表 | `config/field_mapping.yaml` → `receipt.table_id` | 存储收款记录 |
   | 假设表 | `config/field_mapping.yaml` → `assumption.table_id` | 产品类型映射 |
   | 周报汇总表 | `config/field_mapping.yaml` → `report_summary.table_id` | 周报数据（需新建） |
   | 未收款客户明细表 | `config/field_mapping.yaml` → `unpaid_customer_detail.table_id` | 未收款明细（需新建） |
   | 年未收款汇总表 | `config/field_mapping.yaml` → `unpaid_year_summary.table_id` | 年末收款汇总（需新建） |

   > 📌 周报相关的表如果不存在，脚本会自动创建。

---

### 第四步：添加飞书应用为表格协作者

⚠️ **这一步很重要，否则会出现「Forbidden」错误！**

1. 打开飞书多维表格
2. 点击右上角 **「分享」** 或 **「协作」**
3. 搜索你创建的飞书应用名称（如：`fxt-财务助手`）
4. 添加为协作者，授予 **「可编辑」** 权限

---

### 第五步：配置飞书机器人 Webhook（可选，用于提交通知）

如果需要飞书消息通知功能：

1. 打开飞书，进入目标群聊
2. 群设置 → **「群机器人」** → **「添加机器人」** → **「自定义机器人」**
3. 设置机器人名称，复制 **Webhook 地址**

   > 📌 这就是配置项 `{你的飞书机器人Webhook地址}`

4. 将 Webhook 地址填入 `submission_monitor.py` 中的 `WEBHOOK` 变量

---

### 第六步：配置公网/内网地址（可选，用于表单服务）

如果需要通过网页表单让业务员提交开票申请：

1. 确认部署服务器的内网 IP 或公网域名

   ```bash
   # Windows 查看 IP
   ipconfig
   # 查找 IPv4 地址，如 192.168.1.100
   ```

2. 如果配置了公网映射，将地址填入以下位置：
   - `config/config.yaml` → `form_url`：`{你的公网表单地址}`
   - `config/config.yaml` → `form_password`：`{你的表单密码}`（自定义一个）
   - `submission_monitor.py` → `BASE_URL`：`{你的公网服务器地址}`
   - `invoice/form_server.py` → `public_url`：`{你的公网表单地址}`

   > 📌 如果不需要网页表单功能，可跳过此步骤。

---

### 第七步：填入配置信息

将前面获取的凭证和地址，填入 `config/.env` 文件：

```bash
# 复制配置模板
cp config/.env.example config/.env
```

然后编辑 `config/.env`，填入你的实际信息：

```ini
# ============== 飞书应用凭证 ==============
FEISHU_APP_ID=cli_xxxxxxxxxxxxxx      # 第二步获取的 App ID
FEISHU_APP_SECRET=xxxxxxxxxxxxxxxx    # 第二步获取的 App Secret

# ============== 多维表格配置 ==============
BITABLE_APP_TOKEN=XXXXXXXXXXXXXX      # 第三步获取的 App Token

# ============== 开票模块配置 ==============
WORD_TEMPLATE_PATH=config/开票申请表模板.docx
WORD_OUTPUT_DIR=C:/Users/你的用户名/Desktop/开票申请表

# ============== 数据备份配置 ==============
REPORT_OUTPUT_DIR=C:/Users/你的用户名/Desktop/周报

# ============== 对比表模块配置 ==============
COMPARISON_OUTPUT_DIR=C:/Users/你的用户名/Desktop/对比表
EXCEL_2025_PATH=C:/Users/你的用户名/Desktop/开票收款表正式数据.xlsx
```

---

### 第八步：验证配置

在命令行运行以下命令测试配置是否正确：

```bash
cd C:\Users\你的用户名\Desktop\fxt-财务智能助手
python shared/feishu_api.py
```

如果输出 `✓ 成功获取 tenant_access_token`，说明配置正确。

---

## 配置文件速查

| 文件 | 用途 |
|------|------|
| `config/.env` | 飞书凭证 + 输出路径（必须配置） |
| `config/config.yaml` | 业务类型选项、表单密码 |
| `config/field_mapping.yaml` | 飞书表格字段映射、Table ID |
| `config/report_rules.yaml` | 周报分类与计算规则 |

---

## 目录结构

```
fxt-财务智能助手/
├── README.md                         # 本文件
├── SKILL.md                          # AI 助手指令入口
├── requirements.txt                  # Python 依赖
├── submission_monitor.py             # 表单提交监控
├── server_daemon.py                  # 服务器守护进程
├── 内网表单部署指南.md               # 内网部署说明
│
├── config/                           # 配置目录
│   ├── .env                          # 飞书凭证（需自行创建）
│   ├── .env.example                  # 配置模板
│   ├── config.yaml                   # 业务配置
│   ├── field_mapping.yaml            # 字段映射
│   ├── report_rules.yaml             # 周报规则
│   └── 开票申请表模板.docx           # Word 模板
│
├── shared/                           # 共享模块
│   └── feishu_api.py                 # 飞书 API 封装
│
├── invoice/                          # 开票模块
│   ├── collect_info.py               # 信息收集
│   ├── write_to_bitable.py           # 写入飞书
│   ├── generate_word.py              # 生成 Word
│   ├── match_invoice_bitable.py      # 发票回填
│   ├── form_server.py                # 表单服务器
│   └── form_entry.py                 # 表单入口
│
├── receipt/                          # 收款模块
│   └── match_receipt.py              # 收款匹配
│
├── report/                           # 报表模块
│   ├── generate_weekly.py            # 周报生成
│   ├── generate_comparison.py        # 对比表生成
│   └── export_backup.py              # 数据备份
│
└── examples/                         # 使用示例
    └── sample.md
```

---

## Web 表单服务器（让业务员在线提交开票申请）

### 工作原理

```
业务员电脑（浏览器）    →    你的电脑（运行表单服务器）    →    飞书多维表格
       ↓                            ↓                              ↓
  填写HTML表单         →    POST /submit 接收数据    →   自动写入 + 生成Word
```

### 启动方式

**方式一：单次模式（适合临时使用）**

```bash
cd C:\Users\你的用户名\Desktop\fxt-财务智能助手
python run_server.py
```

启动后会自动打开浏览器，等待填写提交。一次提交后服务器关闭。

**方式二：守护进程模式（适合长期部署）**

```bash
cd C:\Users\你的用户名\Desktop\fxt-财务智能助手
python server_daemon.py
```

服务器持续运行，每次提交存为 JSON 文件，由监控脚本自动处理。按 `Ctrl+C` 停止。

### 启动后你会看到

```
本机访问：http://127.0.0.1:8888/form
内网访问（发给业务员）：http://192.168.1.100:8888/form
```

把"内网访问"的链接发给业务员即可。如果配置了公网映射（第六步），公网链接也可以直接发给外部人员。

### 配置说明

| 配置项 | 文件位置 | 说明 |
|--------|---------|------|
| 表单密码 | `config/config.yaml` → `form_password` | 访问表单需要的密码 |
| 公网地址 | `config/config.yaml` → `form_url` | 公网映射后的完整地址 |
| 服务器端口 | `server_daemon.py` → `PORT` | 默认 8888，可通过环境变量 `FORM_PORT` 修改 |

---

## 提交监控（自动处理表单提交）

### 工作原理

`submission_monitor.py` 在后台运行，每 10 秒扫描 `submissions/` 目录：

```
检测到新 JSON 文件  →  写入飞书多维表格  →  生成 Word 申请表  →  发送飞书消息通知
```

### 启动方式

监控脚本会在 `server_daemon.py` 启动时自动拉起。也可以单独启动：

```bash
cd C:\Users\你的用户名\Desktop\fxt-财务智能助手
python submission_monitor.py
```

### 配置说明

| 配置项 | 文件位置 | 说明 |
|--------|---------|------|
| Webhook 地址 | `submission_monitor.py` → `WEBHOOK` | 飞书群机器人 Webhook，用于发送提交通知 |
| 服务器地址 | `submission_monitor.py` → `BASE_URL` | 用于生成 Word 文件下载链接 |
| 公网表单地址 | `invoice/form_server.py` → `public_url` | 内网部署时的公网访问地址（可选） |

---

## 完整部署工作流

以公网部署为例：

```bash
# 1. 启动守护进程（表单服务器 + 监控）
cd C:\Users\你的用户名\Desktop\fxt-财务智能助手
python server_daemon.py

# 输出：
# 监控脚本已启动
# 表单服务器已启动，端口 8888
# 提交数据保存至: .../submissions/
# 访问地址: http://0.0.0.0:8888/form

# 2. 将公网链接发给业务员
# http://你的公网地址/form

# 3. 业务员填写提交 → 自动写入飞书 → 飞书群收到通知
```

---

## 常见问题

**Q: 提示"获取 token 失败"？**
检查 `.env` 中 `FEISHU_APP_ID` 和 `FEISHU_APP_SECRET` 是否正确，应用是否已发布。

**Q: 提示"Forbidden"？**
需要在多维表格中添加飞书应用为协作者（第四步）。

**Q: Word 生成失败？**
检查 `WORD_OUTPUT_DIR` 路径对应的文件夹是否存在。

**Q: 周报数据不完整？**
检查飞书表格中"业务类型"、"产品类型"等分类字段是否填写完整。

**Q: 如何获取每个数据表的 Table ID？**
在多维表格中点击对应数据表，URL 中的 `table=` 参数就是 Table ID。

**Q: 配置完成后如何测试？**
在命令行运行 `python shared/feishu_api.py`，看到成功信息即可。

---

## 更新日志

| 版本 | 日期 | 更新内容 |
|------|------|----------|
| v1.6 | 2026-04-19 | 新增数据备份功能 |
| v1.5 | 2026-04-18 | 新增开票收款对比表功能 |
| v1.4 | 2026-04-16 | 新增未收款客户明细表和年未收款汇总表 |
| v1.3 | 2026-04-16 | 新增收款匹配功能 |
| v1.2 | 2026-04-15 | 周报功能新增写入飞书仪表盘 |
| v1.1 | 2026-04-14 | 新增新用户配置指引 |
| v1.0 | 2026-04-11 | 初始版本，合并开票录入与周报生成 |
