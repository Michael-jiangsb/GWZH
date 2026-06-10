# 机关公文排版工具 — 统信UOS/龙芯MIPS64 版

## 适用平台

| 项目 | 要求 |
|------|------|
| 操作系统 | 统信UOS 专业版(1050) |
| 内核版本 | 4.19.0-loongson-3-desktop |
| 处理器 | 龙芯 Loongson-3A4000 (MIPS64) |
| Python | 3.7+（系统预装） |
| 磁盘空间 | 约 200MB |

## 快速安装

1. 将 `gw-formatter-uos-mips64.tar.gz` 解压到任意目录
2. 打开终端，进入解压目录
3. 运行安装脚本：

```bash
cd gw-formatter-uos-mips64
bash install.sh
```

安装过程会自动：
- 检测 Python 3 环境
- 安装 pip（如缺失）
- 安装 Flask、python-docx 等依赖
- 创建桌面快捷方式

## 使用方法

### 方式一：终端启动

```bash
bash start.sh
```

### 方式二：桌面快捷方式

在开始菜单中找到「**机关公文排版工具**」，点击启动。

### 方式三：手动启动

```bash
python3 app.py
```

启动后，浏览器访问 **http://localhost:5000** 即可使用。

## 功能说明

- **上传排版**：上传 .docx 文件，自动按公文格式规范排版
- **参数调节**：可自定义页边距、行距、字体等排版参数
- **A4 预览**：排版后可在线预览效果
- **下载结果**：排版完成后下载格式化后的 .docx 文件

## 排版规范

| 参数 | 默认值 |
|------|--------|
| 上边距 | 3.4 cm |
| 下边距 | 3.0 cm |
| 左右边距 | 2.7 cm |
| 页眉距离 | 1.5 cm |
| 页脚距离 | 2.2 cm |
| 行距 | 30 磅（固定值） |
| 主标题字体 | 方正公文小标宋 二号 居中 |
| 一级标题 | 黑体 三号 |
| 二级标题 | 楷体 三号 |
| 正文字体 | 仿宋 三号 |
| 西文字体 | Times New Roman |
| 首行缩进 | 2 字符 |

## 常见问题

### Q: 提示 "未找到 Python 3"
运行 `sudo apt install python3 python3-pip` 安装 Python。

### Q: pip 安装依赖失败
UOS 仓库可能缺少某些 Python 包。尝试：

```bash
# 先用 apt 安装系统预编译包
sudo apt install python3-lxml python3-markupsafe

# 再 pip 安装纯 Python 包
pip3 install --user flask python-docx werkzeug
```

### Q: 端口 5000 被占用
修改 `app.py` 最后一行的端口号，例如改为 8080：
```python
app.run(host='0.0.0.0', port=8080, debug=False)
```

### Q: 浏览器无法打开页面
1. 确认终端显示 "Running on http://0.0.0.0:5000"
2. 检查防火墙是否阻止了 5000 端口
3. 尝试用 `http://127.0.0.1:5000` 访问

### Q: 字体显示不正确
统信UOS 需要安装公文所需字体：
- 方正小标宋简体
- 仿宋_GB2312
- 楷体_GB2312
- 黑体

可从 Windows 系统复制字体文件到 `/usr/share/fonts/` 目录。

## 技术架构

- **后端**：Python Flask
- **文档处理**：python-docx
- **前端**：单页 HTML（内嵌 CSS/JS，无外部依赖）
- **部署方式**：直接运行 Python 脚本，无需 PyInstaller 打包
