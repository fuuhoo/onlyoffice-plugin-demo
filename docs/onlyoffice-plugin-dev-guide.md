# OnlyOffice 8.2 插件开发详细文档

## 一、架构原理

### 1.1 iframe 嵌套结构

OnlyOffice 编辑器的 iframe 结构：

```
外部页面 (localhost:3004)
  └─ OnlyOffice 编辑器 iframe (172.17.4.35:8090)
       └─ 插件 iframe (localhost:3004)    ← 插件运行在这里
```

### 1.2 通信方案对比

| 方案 | 可行性 | 说明 |
|------|--------|------|
| `iframe.contentWindow.postMessage` | ❌ | 消息到编辑器 iframe 停止，不穿透到插件 iframe |
| 后端队列 + 插件轮询 | ✅ | 可靠但需要后端 |
| **`window.top.addEventListener` + `window.top.postMessage`** | ✅ | 纯前端，已验证 |

### 1.3 为什么 postMessage 能工作

`postMessage` 的目标必须是消息接收方的 `window` 对象。直接发到编辑器 iframe 不会穿透到插件 iframe。

但插件和外部页面共享同一个 `window.top`：

```javascript
// 插件中
window.top === 外部页面的 window  // true

// 因此
window.top.addEventListener('message', fn)  // 插件监听
window.top.postMessage(msg, '*')            // 外部页面发送
// → 插件的 fn 会被触发
```

---

## 二、OnlyOffice 插件基础

### 2.1 插件文件结构

```
my-plugin/
├── config.json    # 插件声明
└── index.html     # 插件逻辑
```

### 2.2 config.json 字段

```json
{
  "name": "插件名称",
  "guid": "asc.unique-id",       // 唯一标识，autostart 使用
  "version": "1.0.0",
  "variations": [{
    "url": "index.html",          // 插件入口页面
    "EditorsSupport": ["word"],   // 支持的编辑器：word / cell / slide
    "isVisual": false,            // true=有UI面板，false=后台运行
    "isSystem": true,             // 系统级插件
    "isInsideMode": true,         // 在编辑器内部运行
    "initDataType": "none"        // 初始化数据类型
  }]
}
```

### 2.3 插件生命周期

```javascript
window.Asc.plugin.init = function() {
  // 插件初始化，只调用一次
};

window.Asc.plugin.button = function(id) {
  // 用户点击插件按钮时调用
};
```

### 2.4 必须加载 Plugin API

每个插件 HTML 必须在 `<head>` 中加载：

```html
<script src="https://onlyoffice.github.io/sdkjs-plugins/v1/plugins.js"></script>
```

否则 `window.Asc` 为 `undefined`，报错 `Cannot read properties of undefined (reading 'plugin')`。

---

## 三、Word 插入文本 — 技术细节

### 3.1 插入文本的两种方式

**方式一：executeMethod('PasteText')**

```javascript
window.Asc.plugin.executeMethod('PasteText', ['要插入的文本'], function() {
  console.log('插入成功');
});
```

- 在光标位置粘贴纯文本
- 支持回调

**方式二：callCommand + Office JS API**

```javascript
window.Asc.plugin.callCommand(function() {
  var doc = Api.GetDocument();
  var para = Api.CreateParagraph();
  para.AddText('要插入的文本');
  doc.InsertContent([para]);
}, false);
```

- 可以创建富文本（加粗、颜色等）
- 第二个参数 `false` 表示不关闭插件窗口
- 在隔离上下文中执行，只能访问 Office JS API

### 3.2 消息协议

| 方向 | source | type | 附加字段 |
|------|--------|------|----------|
| 外部 → 插件 | `vue-app` | `INSERT_TEXT` | `text: string` |
| 插件 → 外部 | `onlyoffice-insert-plugin` | `PLUGIN_READY` | — |
| 插件 → 外部 | `onlyoffice-insert-plugin` | `INSERT_DONE` | `text: string` |
| 插件 → 外部 | `onlyoffice-insert-plugin` | `INSERT_ERROR` | `text, error` |

---

## 四、Excel 单元格坐标 — 技术细节

### 4.1 获取活动单元格

```javascript
var script =
  "var sheet = Api.GetActiveSheet();" +
  "var cell = sheet.ActiveCell;" +
  "var val = cell.GetValue();" +
  "var addr = cell.GetAddress(true,true,'xlA1',false);" +
  "JSON.stringify({addr:addr,val:val});";

window.Asc.plugin.executeMethod("Command", [{ "c": script }], function(ret) {
  var data = JSON.parse(ret);
  // data.addr = "A1", data.val = "值"
});
```

### 4.2 关键 API

| API | 说明 | 返回 |
|-----|------|------|
| `Api.GetActiveSheet()` | 获取活动工作表 | ApiWorksheet |
| `sheet.ActiveCell` | 获取活动单元格 | ApiRange |
| `cell.GetAddress(RowAbs, ColAbs, RefStyle, External)` | 获取地址 | string |
| `cell.GetValue()` | 获取值 | string |

**GetAddress 参数：**

| 参数 | 类型 | 说明 | 推荐值 |
|------|------|------|--------|
| RowAbs | boolean | 行绝对引用 | `true` |
| ColAbs | boolean | 列绝对引用 | `true` |
| RefStyle | string | 引用样式 | `"xlA1"` |
| External | boolean | 外部引用 | `false` |

### 4.3 消息协议

| 方向 | source | type | payload |
|------|--------|------|---------|
| 插件 → 外部 | `onlyoffice-cell-plugin` | `CELL_CLICKED` | `{ address: "A1", value: "xxx" }` |

### 4.4 轮询机制

插件每 300ms 检测一次活动单元格，通过比较地址避免重复发送：

```javascript
if (data.addr && data.addr !== lastAddr) {
  lastAddr = data.addr;
  window.top.postMessage({ ... });
}
```

---

## 五、环境配置

### 5.1 CORS

OnlyOffice 服务器（如 `172.17.4.35:8090`）加载插件配置时是跨域请求，静态服务器必须配置 CORS：

```
Access-Control-Allow-Origin: *
```

**Vite（推荐）：**

```javascript
// vite.config.js
export default {
  server: {
    cors: true,
    headers: { 'Access-Control-Allow-Origin': '*' }
  }
}
```

**Nginx：**

```nginx
location /plugins/ {
    add_header Access-Control-Allow-Origin *;
}
```

### 5.2 编辑器创建

```javascript
new DocsAPI.DocEditor('container-id', {
  document: {
    fileType: 'docx',        // docx / xlsx / pptx
    key: 'unique-key',       // 文档唯一标识
    title: 'document.docx',
    url: 'https://...'       // 文档下载地址
  },
  documentType: 'word',      // word / cell / slide
  editorConfig: {
    mode: 'edit',            // edit / view
    callbackUrl: '...',      // 保存回调地址
    plugins: {
      autostart: ['plugin-guid'],
      pluginsData: ['http://host:port/plugins/my-plugin/config.json']
    }
  }
});
```
