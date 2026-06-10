# 机关公文排版工具 — 微信小程序上线方案

## 一、可行性分析

### 核心结论：✅ 可行，推荐 CloudBase 云托管模式

| 方案 | 可行性 | 理由 |
|------|--------|------|
| 小程序端直接运行 Python | ❌ | 小程序运行 JavaScript 沙箱，无法加载 CPython |
| Python → WASM | ❌ | python-docx 依赖 lxml(C扩展)，WASM 编译不稳定 |
| 微信云函数 | ✅ | Python 3.7+ 运行时支持，按量计费，成本低 |
| **CloudBase 云托管 (推荐)** | ✅ | 完整 Flask 容器，HTTPS 自动配置，弹性伸缩 |

### 推荐架构

```
┌──────────────────┐        HTTPS         ┌─────────────────────────┐
│   微信小程序       │ ◄──────────────────► │  CloudBase 云托管        │
│                   │                     │                         │
│  pages/index      │  wx.uploadFile      │  Flask + python-docx    │
│  pages/preview    │  wx.request         │  /api/format            │
│  pages/result     │  wx.downloadFile    │  /api/preview           │
│                   │                     │  /api/download          │
└──────────────────┘                     └─────────────────────────┘
```

## 二、部署步骤

### 步骤1：开通 CloudBase 环境

1. 访问 [腾讯云 CloudBase 控制台](https://console.cloud.tencent.com/tcb)
2. 点击「新建环境」，选择「按量计费」
3. 环境名称：`gw-formatter`
4. 开启「云托管」功能

### 步骤2：准备部署文件

项目根目录需包含以下文件：

```
gw-formatter-cloud/
├── Dockerfile
├── container.yaml
├── app.py           (Flask 应用)
├── requirements.txt
└── frontend/
    └── index.html   (静态前端页面)
```

#### Dockerfile

```dockerfile
FROM python:3.10-slim

WORKDIR /app

# 安装中文字体（可选，用于预览渲染）
RUN apt-get update && apt-get install -y --no-install-recommends \
    fonts-wqy-microhei fonts-wqy-zenhei \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .
COPY frontend/ ./frontend/

EXPOSE 5000

CMD ["python", "app.py"]
```

#### container.yaml

```yaml
# CloudBase 云托管配置
name: gw-formatter
container:
  port: 5000
  cpu: 0.5
  mem: 1
  minNum: 0      # 最小实例数（0=无请求时缩容到0，节省成本）
  maxNum: 3      # 最大实例数
  policyType: cpu
  policyThreshold: 60
```

#### requirements.txt

```
flask==3.0.0
python-docx==1.1.0
werkzeug==3.0.1
```

### 步骤3：部署到云托管

**方式A：CLI 部署（推荐）**

```bash
# 安装 CloudBase CLI
npm install -g @cloudbase/cli

# 登录
tcb login

# 部署
tcb cloudrun deploy --envId <你的环境ID>
```

**方式B：控制台上传**

1. 将项目打包为 ZIP
2. 进入 CloudBase 控制台 → 云托管 → 新建服务
3. 上传 ZIP，填写配置参数
4. 点击部署

### 步骤4：获取 HTTPS 域名

部署成功后，CloudBase 自动分配域名：
```
https://<service-name>-<env-id>.ap-shanghai.run.tcloudbase.com
```

### 步骤5：配置小程序合法域名

1. 登录 [微信公众平台](https://mp.weixin.qq.com)
2. 进入「开发管理」→「开发设置」→「服务器域名」
3. 在 `request` 合法域名中添加 CloudBase 域名
4. 在 `uploadFile` 合法域名中添加 CloudBase 域名
5. 在 `downloadFile` 合法域名中添加 CloudBase 域名

### 步骤6：修改小程序 API 地址

修改 `miniprogram/app.js` 中的 `apiBase`：

```javascript
// app.js
App({
  globalData: {
    // 生产环境：CloudBase 云托管域名
    apiBase: 'https://gw-formatter-xxx.ap-shanghai.run.tcloudbase.com',
    taskId: '',
    filename: ''
  }
});
```

## 三、小程序页面规划

| 页面 | 路径 | 功能 |
|------|------|------|
| 首页 | pages/index/index | 选择文件、调整参数、提交排版 |
| 预览页 | pages/preview/preview | 使用 web-view 嵌入 HTML 预览 |
| 结果页 | pages/result/result | 显示排版结果、下载文档 |

### 预览页实现方案

小程序无法直接渲染复杂 HTML/CSS，有两种方案：

**方案A：web-view 嵌入（推荐）**

```xml
<!-- pages/preview/preview.wxml -->
<web-view src="{{previewUrl}}" bindmessage="onMessage"></web-view>
```

将预览 HTML 部署到 CloudBase 静态托管，或使用 data URI 方式加载。

**方案B：rich-text 组件**

后端返回简化的 HTML 片段，使用 `<rich-text nodes="{{nodes}}">` 渲染。局限：不支持完整 CSS 样式。

## 四、成本估算

### CloudBase 云托管（按量计费）

| 资源 | 单价 | 月用量估算 | 月费用 |
|------|------|-----------|--------|
| CPU (核·小时) | ¥0.36 | 30h | ¥10.80 |
| 内存 (GB·小时) | ¥0.09 | 30h | ¥2.70 |
| 流量 (GB) | ¥0.80 | 5GB | ¥4.00 |
| 构建时长 (分钟) | ¥0.05 | 60min | ¥3.00 |
| **月合计** | | | **约 ¥20-30** |

> 注：minNum=0 时，无请求不产生费用；实际费用取决于使用频率和文档大小。

### 替代方案：微信云函数

| 资源 | 单价 | 月用量估算 | 月费用 |
|------|------|-----------|--------|
| 调用次数 | ¥1.38/万次 | 1000次 | ¥0.14 |
| 资源使用量 (GBs) | ¥0.00011108 | 1000次×2s×0.5G | ¥0.11 |
| 外网出流量 | ¥0.80/GB | 5GB | ¥4.00 |
| **月合计** | | | **约 ¥5-10** |

> 云函数成本更低，但有以下限制：
> - 每次执行超时 900s（排版 20MB 文档约需 5-10s，够用）
> - 需将 python-docx 打包为层（Layer）
> - 不支持 WebSocket / 长连接

## 五、上线 Checklist

- [ ] CloudBase 环境开通
- [ ] Docker 镜像构建测试
- [ ] 云托管服务部署
- [ ] HTTPS 域名验证
- [ ] 小程序合法域名配置
- [ ] 小程序前端适配（API 地址切换）
- [ ] 文件上传测试（大文件 20MB）
- [ ] 预览功能测试
- [ ] 参数调整功能测试
- [ ] 小程序审核提交
- [ ] 灰度发布验证
- [ ] 全量上线

## 六、注意事项

1. **字体问题**：云端 Linux 环境默认不含中文字体。排版本身不需要字体文件（只是设置字体名称），但如需服务器端渲染预览图，则需要安装字体包。
2. **冷启动延迟**：minNum=0 时，首次请求会有 5-15s 冷启动延迟。如需低延迟，设置 minNum=1（月费增加约 ¥30）。
3. **文件大小限制**：云托管默认请求体限制为 10MB，需在容器配置中调整为 20MB。
4. **安全考虑**：建议在 `app.py` 中添加简单的 API Key 验证，防止未授权访问。

## 七、备选方案：自建服务器

如果不想使用 CloudBase，可以自建服务器：

```
┌──────────┐     HTTPS      ┌─────────────────┐
│ 微信小程序 │ ◄────────────► │ 云服务器 (2C2G)   │
│          │               │ Nginx + Flask   │
│          │               │ python-docx     │
└──────────┘               └─────────────────┘
```

**要求**：
- 云服务器（阿里云/腾讯云轻量应用服务器，约 ¥50/月）
- 已备案域名 + SSL 证书
- Nginx 反向代理 + HTTPS 配置

**优势**：完全可控，无平台锁定
**劣势**：需自行运维、配置 HTTPS、处理证书续期
