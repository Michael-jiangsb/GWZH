# 机关公文排版小程序 — 部署说明

## 项目结构

```
gw-formatter/
├── backend/                  # Python Flask API 后端
│   ├── app.py                # Flask 主服务
│   ├── format_gw.py          # 排版核心脚本
│   ├── requirements.txt      # Python 依赖
│   ├── uploads/              # 临时上传目录（自动创建）
│   └── results/              # 排版结果目录（自动创建）
│
└── miniprogram/              # 微信小程序前端
    ├── app.js                # 全局配置（API地址在此修改）
    ├── app.json              # 小程序页面路由
    ├── app.wxss              # 全局样式
    ├── images/               # 图片资源（需自行放入）
    │   ├── logo.png          # 小程序 Logo（建议 200×200px）
    │   ├── upload.png        # 上传图标（建议 96×96px）
    │   └── docx.png          # Word 文件图标（建议 96×96px）
    ├── pages/
    │   ├── index/            # 首页（文件上传）
    │   └── result/           # 结果页（下载）
    ├── project.config.json
    └── sitemap.json
```

---

## 一、后端部署

### 1. 安装依赖

```bash
cd backend
pip install -r requirements.txt
```

### 2. 启动服务

```bash
python app.py
```

服务启动后监听 `http://0.0.0.0:5000`。

### 3. 生产环境（推荐）

```bash
# 使用 gunicorn 部署
pip install gunicorn
gunicorn -w 4 -b 0.0.0.0:5000 app:app

# 或 uwsgi
pip install uwsgi
uwsgi --http 0.0.0.0:5000 --module app:app --processes 4
```

> ⚠️ 微信小程序要求服务器为 **HTTPS**，需要配置 Nginx + SSL 证书。
> 开发测试可在微信开发者工具中勾选「不校验合法域名」跳过。

---

## 二、小程序配置

### 1. 修改 API 地址

编辑 `miniprogram/app.js`：

```javascript
globalData: {
  // 本地开发
  apiBase: 'http://localhost:5000',
  // 生产环境（必须 HTTPS）
  // apiBase: 'https://your-server.com',
}
```

### 2. 放入图片资源

向 `miniprogram/images/` 目录放入：
- `logo.png`：小程序 Logo（公章或机构标识）
- `upload.png`：上传图标
- `docx.png`：Word 文件图标

### 3. 用微信开发者工具导入

打开微信开发者工具 → 导入项目 → 选择 `miniprogram` 目录
填写 AppID（需在微信公众平台注册小程序）

---

## 三、排版规范

| 元素 | 字体 | 字号 | 对齐 | 备注 |
|------|------|------|------|------|
| 文档标题 | 方正小标宋_GBK | 二号 22pt | 居中 | 文档前部短行 |
| 正文 | 方正仿宋_GBK | 三号 16pt | 两端对齐 | 首行缩进2字符 |
| 一级标题 | 方正黑体_GBK | 三号 16pt | 左对齐 | 模式：一、 |
| 二级标题 | 方正楷体_GBK | 三号 16pt | 左对齐 | 模式：（一） |
| 三级标题 | 方正仿宋_GBK 加粗 | 三号 16pt | 左对齐 | 模式：1. |
| 四级标题 | 方正仿宋_GBK | 三号 16pt | 左对齐 | 模式：（1） |
| 表格表头 | 方正黑体_GBK | 四号 14pt | 居中 | — |
| 表格内容 | 方正仿宋_GBK | 四号 14pt | 左对齐 | — |
| 页码 | 宋体 | 四号 | 居中 | —页— 格式 |

**行距**：固定28磅，段前段后0  
**页边距**：上37mm · 下35mm · 左28mm · 右26mm

---

## 四、字体说明

优先使用方正 GBK 字体（需要安装方正字体库）。
若未安装，自动降级：
- 方正小标宋 → 宋体
- 方正仿宋 → 仿宋_GB2312 → 仿宋
- 方正黑体 → 黑体
- 方正楷体 → 楷体_GB2312 → 楷体

---

## 五、接口说明

| 接口 | 方法 | 说明 |
|------|------|------|
| `GET /` | GET | 健康检查 |
| `POST /api/format` | POST | 上传文档并排版，返回 task_id |
| `GET /api/download/<task_id>` | GET | 下载排版后文件（下载后自动删除） |
| `GET /api/status/<task_id>` | GET | 查询任务状态 |
