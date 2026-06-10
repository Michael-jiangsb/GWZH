# 机关公文排版工具 v11 发布说明

## 新增功能

### 1. 排版预览（可视化）

- **后端**：新增 `extract_doc_preview()` 函数，从排版后的 docx 提取段落文本、字体、字号、对齐、缩进等结构化数据
- **后端**：新增 `GET /api/preview/<task_id>` 路由，返回 JSON 预览数据
- **前端**：新增预览弹窗，渲染为仿 A4 页面效果
  - 支持缩放（40%-200%）
  - 键盘 ESC 关闭
  - 点击遮罩关闭
  - 自动识别段落类型（标题/正文/日期）并应用对应字体样式

### 2. 可调参数排版

- **后端**：`format_document()` 函数支持 `params` 字典参数
  - 可调整：页边距（上下左右）、行距、主标题/正文/各级标题的字体和字号、西文字体、首行缩进
  - 未传入的参数自动使用国标默认值
  - 排版完成后自动恢复默认值（线程安全）
- **后端**：新增 `GET /api/defaults` 路由，返回当前默认排版参数
- **后端**：`POST /api/format` 接口支持接收 `params` JSON 参数
- **前端**：新增可折叠「排版参数设置」面板
  - 页边距（4项）、字体字号（8项）、段落设置（2项）
  - 「保存参数」按钮（持久化到 localStorage）
  - 「恢复默认」按钮
  - 页面加载时自动恢复上次保存的参数

### 3. 微信小程序上线方案

- 完成可行性分析报告
- 提供 CloudBase 云托管部署方案
- 包含：Dockerfile、container.yaml、成本估算、上线 Checklist
- 文档位置：`miniprogram/CLOUDBASE_DEPLOY.md`

## 技术变更

| 文件 | 变更 |
|------|------|
| `backend/app.py` | +120行：预览提取、参数化排版、defaults API |
| `frontend/index.html` | 全面重写：+参数面板、+预览弹窗、+缩放控制 |
| `miniprogram/CLOUDBASE_DEPLOY.md` | 新增：完整部署方案文档 |

## 测试验证

- ✅ 语法检查通过
- ✅ `GET /api/defaults` 返回完整默认参数
- ✅ `POST /api/format` 支持自定义参数（页边距/行距/字号）
- ✅ `GET /api/preview` 返回结构化段落数据
- ✅ `GET /api/download` 正常下载排版后文档
- ✅ 自定义参数排版后预览数据显示自定义页边距

## 启动方式

```bash
cd backend
python app.py
# 浏览器打开 http://localhost:5000
```

## 使用流程

1. 展开「排版参数设置」面板，按需调整参数（可选）
2. 上传 .docx 文档
3. 点击「开始排版」
4. 点击「预览排版效果」查看 A4 渲染效果
5. 点击「下载排版后文档」获取 Word 文件
