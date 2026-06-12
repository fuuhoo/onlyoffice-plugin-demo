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

## 快速开始

### 1. 启动静态服务器

```bash
# 必须开启 CORS（OnlyOffice 服务器需要跨域加载插件配置）
npx serve . -p 3000 --cors
# 或
python -m http.server 3000
```

### 2. 打开 Demo

浏览器访问 `http://localhost:3000/demo/index.html`

### 3. 配置并测试

1. 填入 OnlyOffice 服务器地址（如 `http://172.17.4.35:8090`）
2. 填入文档 URL（`.docx` 或 `.xlsx`）
3. 选择通信方式（postMessage / 后端轮询）
4. 点击「加载编辑器」
5. Word：输入文本点击「插入」
6. Excel：点击单元格查看坐标

## 项目结构

```
onlyoffice-plugin-demo/
├── README.md                          # 本文件
├── plugins/
│   ├── insert-text/                   # Word 插入文本插件
│   │   ├── config.json                # 插件配置
│   │   └── index.html                 # 插件逻辑
│   └── cell-tracker/                  # Excel 单元格坐标插件
│       ├── config.json                # 插件配置
│       └── index.html                 # 插件逻辑
├── demo/
│   └── index.html                     # 交互式 Demo 页面
└── docs/
    └── onlyoffice-plugin-dev-guide.md # 详细开发文档
```

## 插件接入指南

### Word 插入文本

**1. 加载插件配置**

```javascript
new DocsAPI.DocEditor('editor', {
  document: { fileType: 'docx', key: 'key', title: 'doc.docx', url: '...' },
  documentType: 'word',
  editorConfig: {
    plugins: {
      autostart: ['asc.sw-insert-text-postmsg'],
      pluginsData: ['http://localhost:3000/plugins/insert-text/config.json']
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
  if (d?.source === 'onlyoffice-insert-plugin' && d.type === 'INSERT_DONE') {
    console.log('插入完成:', d.text);
  }
});
```

### Excel 单元格坐标

**1. 加载插件配置**

```javascript
new DocsAPI.DocEditor('editor', {
  document: { fileType: 'xlsx', key: 'key', title: 'sheet.xlsx', url: '...' },
  documentType: 'cell',
  editorConfig: {
    plugins: {
      autostart: ['asc.{B1C2D3E4-F5A6-7890-ABCD-EF1234567890}'],
      pluginsData: ['http://localhost:3000/plugins/cell-tracker/config.json']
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

## 前置条件

- OnlyOffice Document Server（8.x 版本）
- 静态文件服务器（提供插件配置和代码）
- 浏览器支持 `postMessage`（现代浏览器均支持）

## 常见问题

| 问题 | 原因 | 解决 |
|------|------|------|
| `Cannot read properties of undefined (reading 'plugin')` | 未加载 Plugin API | 在插件 HTML 中添加 `<script src="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins.js">` |
| 插件配置加载失败 (CORS) | 跨域被阻止 | 静态服务器配置 CORS 头 `Access-Control-Allow-Origin: *` |
| postMessage 发了但插件没收到 | 发送目标错误 | 用 `window.top.postMessage` 而非 `iframe.contentWindow.postMessage` |

## License

MIT
