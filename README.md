# Vue2 Excel Export

基于 Vue 2 + xlsx-js-style 的纯前端 Excel 导出工具集，提供可复用的导出组件和可视化代码生成器。

## 功能特性

- **纯前端导出** - 无需后端，浏览器端直接生成 `.xlsx` 文件
- **多级表头** - 支持无限层级表头合并，自动计算合并单元格
- **丰富样式** - 字体、颜色、边框、对齐、行高、列宽、数字格式全面支持
- **四级样式级联** - 内置默认 -> 全局覆盖 -> 列级覆盖 -> 单元格级覆盖
- **可视化配置** - 通过 UI 配置导出参数并生成可直接使用的 Vue 2 组件代码
- **模板管理** - 内置 5 个常用模板，支持自定义模板的增删改查
- **拖拽排序** - HTML5 原生拖拽 API，列顺序调整时自动同步表头合并索引
- **配置持久化** - 自动保存到 localStorage，刷新不丢失，支持 JSON 导入/导出

## 技术栈

| 类别 | 技术 |
|------|------|
| 框架 | Vue 2.7 |
| 构建 | Webpack 5 |
| Excel | xlsx-js-style |
| UI | 纯 CSS（无第三方 UI 库）|

## 快速开始

```bash
# 安装依赖
npm install

# 启动开发服务器
npm run dev

# 构建生产版本
npm run build
```

## 项目结构

```
src/
├── main.js                          # 入口
├── App.vue                          # 根组件（Tab 导航 + keep-alive）
├── components/ExcelExport/
│   ├── ExcelExport.vue              # 可复用导出组件
│   └── excelUtils.js                # Excel 生成核心逻辑
└── pages/
    ├── DemoPage.vue                 # 组件演示（3 个示例）
    ├── GeneratorPage.vue            # 代码生成器 V1（单级表头）
    └── GeneratorPageV3.vue          # 代码生成器 V3（多级表头）
```

## ExcelExport 组件使用

### 基础用法

```vue
<template>
  <ExcelExport
    :headers="headers"
    :data="data"
    fileName="员工薪资表"
    sheetName="薪资"
  >
    <button>导出 Excel</button>
  </ExcelExport>
</template>

<script>
import ExcelExport from '@/components/ExcelExport/ExcelExport.vue'

export default {
  components: { ExcelExport },
  data() {
    return {
      headers: [
        [
          { label: '姓名', prop: 'name' },
          { label: '部门', prop: 'department' },
          { label: '薪资', prop: 'salary' }
        ]
      ],
      data: [
        { name: '张三', department: '技术部', salary: 15000 },
        { name: '李四', department: '市场部', salary: 12000 }
      ]
    }
  }
}
</script>
```

### 多级表头

```js
headers: [
  // 第一行：合并单元格
  [
    { label: '员工信息', colspan: 2 },
    { label: '薪资详情', colspan: 2 }
  ],
  // 第二行（叶子行）：每列对应一个 prop
  [
    { label: '姓名', prop: 'name' },
    { label: '部门', prop: 'department' },
    { label: '基本工资', prop: 'baseSalary' },
    { label: '奖金', prop: 'bonus' }
  ]
]
```

### Props

| 属性 | 类型 | 说明 |
|------|------|------|
| headers | Array | 表头配置（二维数组，必填）|
| data | Array | JSON 数据数组 |
| fileName | String | 导出文件名 |
| sheetName | String | 工作表名称 |
| colWidths | Array | 各列宽度 |
| headerRowHeight | Number/Array | 表头行高 |
| dataRowHeight | Number/Array | 数据行高 |
| headerStyle | Object | 全局表头样式 |
| cellStyle | Object | 全局数据样式 |
| colStyles | Array | 各列样式覆盖 |
| dataMerges | Array | 数据区合并规则 |
| beforeExport | Function | 导出前钩子 |

### Events

| 事件 | 说明 |
|------|------|
| export-success | 导出成功 |
| export-error | 导出失败 |

## 代码生成器 V3

内置可视化代码生成器，通过 UI 配置即可生成完整的 Vue 2 组件代码：

1. **列配置** - 添加/删除/拖拽排序列，设置对齐、字体、字号等
2. **表头合并** - 添加父级行，配置多级表头合并分组
3. **全局样式** - 统一设置字体、字号、背景色、行高等
4. **实时预览** - 表头预览 + 完整数据预览，样式实时同步
5. **导出 Excel** - 直接下载验证效果
6. **生成代码** - 一键生成可复制的 Vue 2 SFC 代码

### 模板管理

- 5 个内置模板：员工薪资表、考勤统计表、销售报表、项目进度表、学生成绩表
- 自定义模板支持：保存修改、另存为新模板、改名、删除
- 选中状态持久化，页面刷新后保持

## 内置智能功能

- **prop 推断** - 40+ 中英文字段映射，输入中文名自动生成英文 prop
- **Excel 导入** - 支持 .xlsx/.xls/.csv，A 列为标签 B 列为 prop
- **金额检测** - 薪资/价格等关键词自动应用 `#,##0.00` 格式
- **模拟数据** - 15+ 字段类别自动生成 5 行不重复测试数据
- **撤销机制** - 最多 30 步回退

## 许可证

MIT
