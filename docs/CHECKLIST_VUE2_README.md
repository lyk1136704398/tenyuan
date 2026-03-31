# 检点系统 Vue2 模块化重构

## 📁 文件结构

```
templates/
  ├── checklist.html          # 原 Vue3 单文件版本
  └── checklist-vue2.html     # 新 Vue2 模块化版本

static/
  ├── css/
  │   ├── style.css           # 全局样式
  │   └── checklist.css       # 检点系统专用样式
  └── js/
      ├── vue.min.js          # Vue 2 库
      ├── checklist-api.js    # API 调用模块
      ├── checklist-utils.js  # 工具函数模块
      └── checklist-app.js    # Vue 应用主文件
```

## 🎯 模块说明

### 1. **checklist-api.js** - API调用模块
封装所有后端API调用，提供统一接口：
- `ChecklistAPI.previewExcel(file)` - 预览Excel文件
- `ChecklistAPI.executeChecklist(params)` - 执行检点

### 2. **checklist-utils.js** - 工具函数模块
提供通用工具函数：
- `base64ToBlob()` - Base64转Blob
- `downloadBlob()` - 下载Blob文件
- `formatDate()` - 日期格式化
- `validateFileType()` - 文件类型验证
- `getStatusText()` - 状态文本映射
- `showError()/showSuccess()` - 消息提示

### 3. **checklist-app.js** - Vue应用主文件
Vue 2应用逻辑：
- 数据管理（data）
- 计算属性（computed）
- 方法定义（methods）
- 生命周期钩子

### 4. **checklist.css** - 样式文件
独立的CSS样式文件，包含所有检点系统相关样式

### 5. **checklist-vue2.html** - HTML模板
干净的HTML模板，按顺序加载：
1. Vue.min.js
2. checklist-utils.js
3. checklist-api.js
4. checklist-app.js

## 🚀 访问地址

- **Vue3 版本**: http://localhost:8000/easydata/checklist
- **Vue2 模块化版本**: http://localhost:8000/easydata/checklist-v2

## 📝 使用说明

### 基本使用
1. 访问 `/easydata/checklist-v2`
2. 上传检点表和BOM表
3. 可选：开启AI增强模式并输入API Key
4. 点击"开始检点"
5. 查看结果并下载报告

### 开发调试
```javascript
// 在浏览器控制台中：
console.log(ChecklistAPI);    // 查看API模块
console.log(ChecklistUtils);  // 查看工具函数
```

## ✨ Vue2 vs Vue3 差异

| 特性 | Vue3 | Vue2 |
|------|------|------|
| 入口方式 | `createApp().mount()` | `new Vue()` |
| 响应式 | `ref()`, `computed()` | `data`, `computed` |
| 组合式API | 支持 | 不支持（选项式API） |
| 模板语法 | 相同 | 相同 |
| 性能 | 更好 | 良好 |

## 🔧 扩展开发

### 添加新API
在 `checklist-api.js` 中：
```javascript
const ChecklistAPI = {
    // ... 现有代码
    
    async newFunction(params) {
        const resp = await fetch(`${this.baseURL}/api/new-endpoint`, {
            method: 'POST',
            body: JSON.stringify(params)
        });
        return await resp.json();
    }
};
```

### 添加新工具函数
在 `checklist-utils.js` 中：
```javascript
const ChecklistUtils = {
    // ... 现有代码
    
    newUtilityFunction(param) {
        // 实现逻辑
        return result;
    }
};
```

### 修改Vue逻辑
在 `checklist-app.js` 中：
```javascript
new Vue({
    el: '#app',
    data: {
        // 添加新数据
        newData: null
    },
    methods: {
        // 添加新方法
        newMethod() {
            // 实现逻辑
        }
    }
});
```

## 🐛 常见问题

**Q: 为什么使用Vue2而不是Vue3?**
A: Vue2更稳定，浏览器兼容性更好，适合企业内部系统

**Q: 如何切换回Vue3版本?**
A: 访问 `/easydata/checklist` 即可使用Vue3版本

**Q: 模块化的优势是什么?**
A: 代码更清晰、易维护、易测试、便于多人协作开发

## 📦 依赖

- Vue 2.x
- 现代浏览器（支持ES6+）
- FastAPI后端

## 📄 许可

与主项目相同
