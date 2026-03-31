# Excel Mapper AI - Vue2 模块化重构

## 📁 文件结构

```
static/js/
  ├── vue.min.js                    # Vue 2 核心库
  │
  # 原有文件 (Vue3)
  ├── api.js                        # 原 Vue3 API模块
  ├── utils.js                      # 原 Vue3 工具函数
  ├── app.js                        # 原 Vue3 应用入口
  ├── pages/
  │   └── index.js                  # 原 Vue3 页面逻辑
  │
  # Vue2 重构文件
  ├── excel-mapper-api.js           # Vue2 API调用模块
  ├── excel-mapper-utils.js         # Vue2 工具函数模块
  ├── excel-mapper-app.js           # Vue2 应用主文件
  │
  # 检点系统 (Vue2)
  ├── checklist-api.js              # 检点系统 API
  ├── checklist-utils.js            # 检点系统工具函数
  └── checklist-app.js              # 检点系统应用
```

## 🎯 模块说明

### 1. Excel Mapper 主系统

#### `excel-mapper-api.js` - API调用模块
封装所有后端API调用：
```javascript
ExcelMapperAPI.upload(file, configName)        // 上传转换
ExcelMapperAPI.preview(file, sheetName)        // 预览Excel
ExcelMapperAPI.processWithConfig(file, config) // 使用配置处理
ExcelMapperAPI.saveConfig(config)              // 保存配置
ExcelMapperAPI.getConfigs()                    // 获取配置列表
ExcelMapperAPI.getConfig(name)                 // 获取指定配置
ExcelMapperAPI.deleteConfig(name)              // 删除配置
ExcelMapperAPI.getDefaults()                   // 获取默认配置
```

#### `excel-mapper-utils.js` - 工具函数模块
提供Excel处理相关工具：
```javascript
ExcelMapperUtils.indexToColumnLetter(index)           // 列索引转字母
ExcelMapperUtils.extractAllCabinetFields(rowData)     // 提取柜信息
ExcelMapperUtils.extractValueFromRow(...)             // 提取行值
ExcelMapperUtils.findKeywordInRow(rowData, keywords)  // 查找关键词
ExcelMapperUtils.findValueColumn(...)                 // 查找值所在列
ExcelMapperUtils.columnSynonyms                       // 列同义词配置
ExcelMapperUtils.standardColumns                      // 标准列定义
```

#### `excel-mapper-app.js` - Vue2应用主文件
完整的Vue 2应用实现，包含：
- **数据管理** (data)
- **计算属性** (computed)
- **生命周期钩子** (created, mounted)
- **方法定义** (methods)

### 2. 检点系统 (已完成)

详见 `CHECKLIST_VUE2_README.md`

## 🔄 Vue3 vs Vue2 差异对比

### 入口方式
```javascript
// Vue3
const app = Vue.createApp(IndexPage);
app.mount('#app');

// Vue2
new Vue({
    el: '#app',
    // ...选项
});
```

### 组合式 API vs 选项式 API
```javascript
// Vue3 (Composition API)
setup() {
    const { ref, reactive, computed, onMounted } = Vue;
    const data = ref(null);
    const processData = () => { ... };
    
    return { data, processData };
}

// Vue2 (Options API)
new Vue({
    data: {
        data: null
    },
    methods: {
        processData() { ... }
    }
});
```

### 响应式数据
```javascript
// Vue3
const data = ref(null);
const obj = reactive({});

// Vue2
this.data = null;
this.obj = {};
```

### 动态属性设置
```javascript
// Vue3
obj.value.newProp = 'value';  // 自动响应式

// Vue2
this.$set(this.obj, 'newProp', 'value');  // 需要使用$set
```

## 📦 使用方法

### HTML引入顺序
```html
<!-- Vue 2 库 -->
<script src="static/js/vue.min.js"></script>

<!-- 工具函数 -->
<script src="static/js/excel-mapper-utils.js"></script>

<!-- API模块 -->
<script src="static/js/excel-mapper-api.js"></script>

<!-- Vue应用 -->
<script src="static/js/excel-mapper-app.js"></script>
```

### 浏览器控制台调试
```javascript
// 查看全局对象
console.log(ExcelMapperAPI);     // API模块
console.log(ExcelMapperUtils);   // 工具函数
```

## ✨ 核心功能

### 1. 文件上传
- 拖拽上传
- 点击选择
- 多Sheet支持

### 2. 配置向导
- 步骤1: 选择分类行（可选）
- 步骤2: 选择柜信息行
- 步骤3: 选择BOM表头行
- 步骤4: 配置过滤关键词

### 3. 智能匹配
- 自动匹配柜信息字段
- 自动匹配BOM列映射
- 手动调整支持

### 4. 配置管理
- 保存配置
- 加载配置
- 删除配置
- 配置预览

## 🔧 开发指南

### 添加新API
```javascript
// excel-mapper-api.js
ExcelMapperAPI.newFunction = async function(params) {
    const res = await fetch(`${ROOT_PATH}api/new-endpoint`, {
        method: 'POST',
        body: JSON.stringify(params)
    });
    return await res.json();
};
```

### 添加新工具函数
```javascript
// excel-mapper-utils.js
ExcelMapperUtils.newUtility = function(param) {
    // 实现逻辑
    return result;
};
```

### 修改Vue逻辑
```javascript
// excel-mapper-app.js
new Vue({
    data: {
        // 添加新数据
        newData: null
    },
    computed: {
        // 添加计算属性
        newComputed() {
            return this.newData * 2;
        }
    },
    methods: {
        // 添加新方法
        newMethod() {
            this.newData = 100;
        }
    }
});
```

## 📋 Vue2 最佳实践

### 1. 响应式更新
```javascript
// ❌ 错误 - 新属性不会响应
this.obj.newProp = 'value';

// ✅ 正确 - 使用$set
this.$set(this.obj, 'newProp', 'value');

// ❌ 错误 - 数组索引赋值不响应
this.arr[0] = 'new';

// ✅ 正确 - 使用$set或splice
this.$set(this.arr, 0, 'new');
// 或
this.arr.splice(0, 1, 'new');
```

### 2. 删除响应式属性
```javascript
// ❌ 错误
delete this.obj.prop;

// ✅ 正确
this.$delete(this.obj, 'prop');
```

### 3. 数组操作
```javascript
// ✅ 响应式方法
this.arr.push(item);
this.arr.pop();
this.arr.splice(index, 1);
this.arr.sort();
this.arr.reverse();

// ❌ 不响应
this.arr[index] = newValue;  // 使用$set代替
this.arr.length = 0;         // 使用splice代替
```

## 🐛 常见问题

**Q: 为什么数据更新了但视图没变？**
A: 可能是直接给对象添加了新属性，使用 `this.$set()` 代替

**Q: 如何在Vue2中实现组合式API的效果？**
A: 可以使用 `@vue/composition-api` 插件，或者用Mixin拆分逻辑

**Q: Vue2和Vue3可以共存吗？**
A: 不建议在同一页面混用，但可以在不同页面分别使用

**Q: 如何从Vue3迁移到Vue2？**
A: 
1. 将 `setup()` 改为 `data/methods/computed`
2. 将 `ref/reactive` 改为 `this.xxx`
3. 使用 `this.$set` 处理动态属性
4. 将生命周期钩子改为选项式

## 📊 性能对比

| 特性 | Vue3 | Vue2 |
|------|------|------|
| 初始化速度 | 更快 | 较快 |
| 运行时性能 | 更好 | 良好 |
| 包体积 | 更小（Tree-shaking） | 较大 |
| 浏览器兼容 | 现代浏览器 | IE9+ |
| 生态成熟度 | 成长中 | 非常成熟 |

## 🎓 学习资源

- [Vue 2 官方文档](https://v2.cn.vuejs.org/)
- [Vue 2 风格指南](https://v2.cn.vuejs.org/v2/style-guide/)
- [Vue 2 API参考](https://v2.cn.vuejs.org/v2/api/)

## 📄 许可

与主项目相同
