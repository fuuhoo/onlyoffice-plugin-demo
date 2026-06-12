# OnlyOffice 8.2 插件示例

Word 插入文本 & Excel 单元格坐标获取的纯前端实现方案。

## 功能

| 功能 | 说明 |
|------|------|
| Word 插入文本 | 从外部页面向 Word 编辑器光标位置插入文本 |
| Excel 单元格坐标 | 实时获取用户点击的 Excel 单元格地址和值 |

## 原理

通过 `window.top.postMessage` 实现纯前端通信，无需后端中转。

```
┌─────────────┐                                      ┌──────────────────┐
│  外部页面    │ ◀──── window.top.postMessage ─────── │  OnlyOffice 插件  │
│  (Vue 等)   │ ──── window.top.postMessage ───────▶ │  (iframe 内运行)   │
└─────────────┘                                      └──────────────────┘
                   共享同一个 window.top，消息双向可达
```

插件运行在 OnlyOffice 的嵌套 iframe 中，但与外部页面共享同一个 `window.top`，因此消息可以直接到达。

> **为什么不用 `iframe.contentWindow.postMessage`？**
>
> OnlyOffice 编辑器有两层 iframe（编辑器 → 插件），消息发到编辑器 iframe 后不会穿透到插件 iframe。
> 但插件和外部页面共享 `window.top`，所以直接在 `window.top` 上监听/发送即可。

## 快速开始

### 1. 安装依赖

```bash
npm install
```

### 2. 启动开发服务器

```bash
npm run dev
```

浏览器访问终端中显示的地址（如 `http://localhost:3004/demo/index.html`）

### 3. 配置并测试

1. 填入 OnlyOffice 服务器地址（如 `http://172.17.4.35:8090`）
2. 填入文档 URL（`.docx` 或 `.xlsx`）
3. 点击「加载编辑器」
4. **Word**：输入文本点击「插入到光标位置」
5. **Excel**：点击单元格，右侧显示坐标

## 项目结构

```
onlyoffice-plugin-demo/
├── README.md
├── package.json
├── vite.config.js                   # Vite 配置（含 CORS）
├── plugins/
│   ├── insert-text/                 # Word 插入文本插件
│   │   ├── config.json
│   │   └── index.html
│   └── cell-tracker/                # Excel 单元格坐标插件
│       ├── config.json
│       └── index.html
├── demo/
│   └── index.html                   # 交互式 Demo
└── docs/
    └── onlyoffice-plugin-dev-guide.md
```

## 插件接入指南

### Word 插入文本

**1. 引入插件**

```javascript
new DocsAPI.DocEditor('editor', {
  document: { fileType: 'docx', key: 'key', title: 'doc.docx', url: '...' },
  documentType: 'word',
  editorConfig: {
    plugins: {
      autostart: ['asc.sw-insert-text-postmsg'],
      pluginsData: ['http://your-host:port/plugins/insert-text/config.json']
    }
  }
});
```

**2. 发送插入请求**

```javascript
window.top.postMessage({
  source: 'vue-app',
  type: 'INSERT_TEXT',
  text: '{{数据源.字段名}}'
}, '*');
```

**3. 监听确认消息**

```javascript
window.addEventListener('message', (event) => {
  const d = event.data;
  if (d?.source === 'onlyoffice-insert-plugin') {
    if (d.type === 'PLUGIN_READY') console.log('插件就绪');
    if (d.type === 'INSERT_DONE') console.log('插入完成:', d.text);
  }
});
```

### Excel 单元格坐标

**1. 引入插件**

```javascript
new DocsAPI.DocEditor('editor', {
  document: { fileType: 'xlsx', key: 'key', title: 'sheet.xlsx', url: '...' },
  documentType: 'cell',
  editorConfig: {
    plugins: {
      autostart: ['asc.{B1C2D3E4-F5A6-7890-ABCD-EF1234567890}'],
      pluginsData: ['http://your-host:port/plugins/cell-tracker/config.json']
    }
  }
});
```

**2. 监听单元格消息**

```javascript
window.addEventListener('message', (event) => {
  const d = event.data;
  if (d?.source === 'onlyoffice-cell-plugin' && d.type === 'CELL_CLICKED') {
    console.log('地址:', d.payload.address);  // "A1", "B3"
    console.log('值:', d.payload.value);
  }
});
```

## 消息协议

### Word 插入文本

| 方向 | source | type | 附加字段 |
|------|--------|------|----------|
| 外部 → 插件 | `vue-app` | `INSERT_TEXT` | `text: string` |
| 插件 → 外部 | `onlyoffice-insert-plugin` | `PLUGIN_READY` | — |
| 插件 → 外部 | `onlyoffice-insert-plugin` | `INSERT_DONE` | `text: string` |
| 插件 → 外部 | `onlyoffice-insert-plugin` | `INSERT_ERROR` | `text, error` |

### Excel 单元格坐标

| 方向 | source | type | payload |
|------|--------|------|---------|
| 插件 → 外部 | `onlyoffice-cell-plugin` | `CELL_CLICKED` | `{ address: "A1", value: "xxx" }` |

## 前置条件

- OnlyOffice Document Server（8.x 版本）
- Node.js（用于启动开发服务器）
- 静态文件服务器需要开启 CORS（Vite 已配置）

## 常见问题

| 问题 | 原因 | 解决 |
|------|------|------|
| `Cannot read properties of undefined (reading 'plugin')` | 插件未加载 Plugin API | 在插件 HTML 的 `<head>` 中添加 `<script src="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins.js">` |
| CORS 错误：`No 'Access-Control-Allow-Origin' header` | 静态服务器未开启 CORS | 使用 Vite（已配置 CORS）或给服务器添加 `Access-Control-Allow-Origin: *` 头 |
| postMessage 发了但插件没收到 | 发送目标错误 | 用 `window.top.postMessage` 而非 `iframe.contentWindow.postMessage` |
| 插件配置可访问但 init 不执行 | 端口不匹配 | 确认「插件来源地址」和实际服务器端口一致 |

## License

MIT
