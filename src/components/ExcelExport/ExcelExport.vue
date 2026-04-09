<template>
  <span class="excel-export-wrapper" @click="handleExport">
    <slot>
      <button type="button">导出 Excel</button>
    </slot>
  </span>
</template>

<script>
import { exportExcel } from './excelUtils'

export default {
  name: 'ExcelExport',
  props: {
    /** 表头配置（必填），二维数组，支持无限层级
     *  每个单元格: { label, prop, colspan, rowspan, style }
     *  colspan/rowspan 自动推导合并规则
     *  style 可覆盖该单元格的字体/对齐等样式 */
    headers: {
      type: Array,
      required: true
    },
    /** JSON 对象数组，通过 prop 映射到列 */
    data: {
      type: Array,
      default: () => []
    },
    /** 工作表名称 */
    sheetName: {
      type: String,
      default: 'Sheet1'
    },
    /** 导出文件名（不含 .xlsx 后缀） */
    fileName: {
      type: String,
      default: 'export'
    },

    // ========== 列宽 & 行高 ==========
    /** 列宽数组，如 [12, 15, 20] */
    colWidths: {
      type: Array,
      default: null
    },
    /** 表头行高（pt），数字=统一高度，数组=每行不同高度 */
    headerRowHeight: {
      type: [Number, Array],
      default: null
    },
    /** 数据行高（pt），数字=统一高度，数组=每行不同高度 */
    dataRowHeight: {
      type: [Number, Array],
      default: null
    },

    // ========== 全局样式 ==========
    /** 表头全局样式，覆盖默认
     *  { font: { name, sz, bold, color }, alignment: { horizontal, vertical, wrapText }, fill, border } */
    headerStyle: {
      type: Object,
      default: null
    },
    /** 数据区全局样式 */
    cellStyle: {
      type: Object,
      default: null
    },

    // ========== 列级样式 ==========
    /** 每列样式覆盖数组，优先级高于全局样式
     *  如: [ { alignment: { horizontal: 'left' } }, { font: { sz: 14 } }, ... ]
     *  同时作用于表头和数据区 */
    colStyles: {
      type: Array,
      default: null
    },

    // ========== 数据区合并 ==========
    /** 数据区域合并规则（行号从 0 开始，会自动偏移表头行数） */
    dataMerges: {
      type: Array,
      default: () => []
    },

    // ========== 钩子 ==========
    /** 导出前钩子，返回 false 阻止导出 */
    beforeExport: {
      type: Function,
      default: null
    }
  },
  methods: {
    async handleExport() {
      try {
        if (this.beforeExport) {
          const result = await this.beforeExport()
          if (result === false) return
        }
        exportExcel({
          headers: this.headers,
          data: this.data,
          sheetName: this.sheetName,
          fileName: this.fileName,
          colWidths: this.colWidths,
          headerRowHeight: this.headerRowHeight,
          dataRowHeight: this.dataRowHeight,
          headerStyle: this.headerStyle,
          cellStyle: this.cellStyle,
          colStyles: this.colStyles,
          dataMerges: this.dataMerges
        })
        this.$emit('export-success')
      } catch (err) {
        this.$emit('export-error', err)
        console.error('[ExcelExport] 导出失败:', err)
      }
    }
  }
}
</script>
