<template>
  <div class="gen-page">
    <transition name="slide">
      <div v-if="toast.show" :class="['toast', toast.type]">{{ toast.msg }}</div>
    </transition>

    <header class="gen-header">
      <h1>ExcelExport 代码生成器</h1>
      <p>可视化配置列属性 · 字体 · 字号 · 对齐 · 行高 → 生成可直接使用的 Vue2 代码</p>
    </header>

    <div class="gen-body">

      <!-- ===== 1. 列配置 ===== -->
      <section class="section">
        <h2>1. 列配置</h2>
        <div class="table-scroll">
          <table class="col-table">
            <thead>
              <tr>
                <th style="width:32px">#</th>
                <th>中文名</th>
                <th>属性名 (prop)</th>
                <th style="width:68px">列宽</th>
                <th style="width:90px">对齐</th>
                <th style="width:110px">字体</th>
                <th style="width:60px">字号</th>
                <th style="width:44px">加粗</th>
                <th style="width:36px"></th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(col, i) in columns" :key="i">
                <td class="center">{{ i + 1 }}</td>
                <td><input v-model="col.label" placeholder="中文名" /></td>
                <td><input v-model="col.prop" placeholder="英文属性名" /></td>
                <td><input v-model.number="col.width" type="number" min="4" max="60" /></td>
                <td>
                  <select v-model="col.align">
                    <option v-for="a in alignOpts" :key="a.v" :value="a.v">{{ a.t }}</option>
                  </select>
                </td>
                <td>
                  <select v-model="col.font">
                    <option v-for="f in fonts" :key="f" :value="f">{{ f }}</option>
                  </select>
                </td>
                <td><input v-model.number="col.fontSize" type="number" min="8" max="36" /></td>
                <td class="center"><input v-model="col.bold" type="checkbox" /></td>
                <td class="center">
                  <button class="btn-x" @click="removeCol(i)" :disabled="columns.length <= 1">×</button>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
        <button class="btn-add" @click="addCol">+ 添加列</button>
      </section>

      <!-- ===== 2. 全局样式 ===== -->
      <section class="section">
        <h2>2. 全局样式</h2>
        <div class="grid4">
          <label>文件名称</label>
          <input v-model="fileName" />
          <label>工作表名</label>
          <input v-model="sheetName" />

          <label>表头行高 (pt)</label>
          <input v-model.number="headerRowHeight" type="number" min="10" max="100" />
          <label>数据行高 (pt)</label>
          <input v-model.number="dataRowHeight" type="number" min="10" max="100" />

          <label>表头字体</label>
          <select v-model="headerFont"><option v-for="f in fonts" :key="f" :value="f">{{ f }}</option></select>
          <label>表头字号</label>
          <input v-model.number="headerFontSize" type="number" min="8" max="36" />

          <label>表头对齐</label>
          <select v-model="headerAlign"><option v-for="a in alignOpts" :key="a.v" :value="a.v">{{ a.t }}</option></select>
          <label>表头背景色</label>
          <div class="color-row">
            <input v-model="headerBgColor" type="color" />
            <span>{{ headerBgColor }}</span>
          </div>

          <label>数据字体</label>
          <select v-model="dataFont"><option v-for="f in fonts" :key="f" :value="f">{{ f }}</option></select>
          <label>数据字号</label>
          <input v-model.number="dataFontSize" type="number" min="8" max="36" />

          <label>数据对齐</label>
          <select v-model="dataAlign"><option v-for="a in alignOpts" :key="a.v" :value="a.v">{{ a.t }}</option></select>
          <span></span><span></span>
        </div>
      </section>

      <!-- ===== 3. 操作 ===== -->
      <div class="action-bar">
        <button class="btn btn-ghost" @click="previewExport">预览导出 Excel</button>
        <button class="btn btn-main" @click="generateCode">生成 Vue2 代码</button>
      </div>

      <!-- ===== 4. 生成的代码 ===== -->
      <section v-if="code" class="section">
        <div class="code-head">
          <h2>生成的 Vue2 代码</h2>
          <button class="btn-copy" @click="copyCode">{{ copyLabel }}</button>
        </div>
        <pre class="code-block"><code>{{ code }}</code></pre>
      </section>
    </div>
  </div>
</template>

<script>
import { exportExcel } from '@/components/ExcelExport/excelUtils'

export default {
  name: 'GeneratorPage',

  data() {
    return {
      toast: { show: false, msg: '', type: 'success' },
      _toastTimer: null,
      copyLabel: '复制代码',
      code: '',

      fonts: ['微软雅黑', '宋体', '黑体', '楷体', '仿宋', 'Arial', 'Times New Roman', 'Calibri'],
      alignOpts: [
        { v: 'left', t: '左对齐' },
        { v: 'center', t: '居中' },
        { v: 'right', t: '右对齐' }
      ],

      columns: [
        { label: '姓名', prop: 'name', width: 12, align: 'left', font: '微软雅黑', fontSize: 11, bold: false },
        { label: '部门', prop: 'department', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
        { label: '基本工资', prop: 'baseSalary', width: 14, align: 'right', font: 'Arial', fontSize: 12, bold: false },
        { label: '备注', prop: 'remark', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false }
      ],

      fileName: '导出文件',
      sheetName: 'Sheet1',
      headerRowHeight: 35,
      dataRowHeight: 22,
      headerFont: '微软雅黑',
      headerFontSize: 12,
      headerAlign: 'center',
      headerBgColor: '#D9E1F2',
      dataFont: '微软雅黑',
      dataFontSize: 11,
      dataAlign: 'left'
    }
  },

  methods: {
    addCol() {
      this.columns.push({ label: '', prop: '', width: 12, align: 'center', font: this.dataFont, fontSize: this.dataFontSize, bold: false })
    },
    removeCol(i) {
      if (this.columns.length > 1) this.columns.splice(i, 1)
    },

    // ---------- 构建配置 ----------

    buildHeaders() {
      return [this.columns.map(c => ({ label: c.label, prop: c.prop }))]
    },

    buildColWidths() {
      return this.columns.map(c => c.width)
    },

    buildHeaderStyle() {
      return {
        font: { name: this.headerFont, bold: true, sz: this.headerFontSize },
        alignment: { horizontal: this.headerAlign, vertical: 'center', wrapText: true },
        fill: { patternType: 'solid', fgColor: { rgb: this.headerBgColor.replace('#', '').toUpperCase() } },
        border: this._border()
      }
    },

    buildCellStyle() {
      return {
        font: { name: this.dataFont, sz: this.dataFontSize },
        alignment: { horizontal: this.dataAlign, vertical: 'center', wrapText: true },
        border: this._border()
      }
    },

    buildColStyles() {
      return this.columns.map(c => {
        const s = {}
        // 只记录与全局不同的属性
        if (c.align !== this.dataAlign) s.alignment = { horizontal: c.align, vertical: 'center', wrapText: true }
        const fontDiff = {}
        if (c.font !== this.dataFont) fontDiff.name = c.font
        if (c.fontSize !== this.dataFontSize) fontDiff.sz = c.fontSize
        if (c.bold) fontDiff.bold = true
        if (Object.keys(fontDiff).length > 0) s.font = fontDiff
        return s
      })
    },

    _border() {
      const b = { style: 'thin', color: { rgb: '000000' } }
      return { top: b, bottom: b, left: b, right: b }
    },

    // ---------- 模拟数据（3 条） ----------

    buildSampleData() {
      var rows = []
      for (var i = 0; i < 3; i++) {
        var row = {}
        this.columns.forEach(function(c) {
          row[c.prop] = this._mockVal(c.prop, i)
        }.bind(this))
        rows.push(row)
      }
      return rows
    },

    /** 根据 prop 属性名智能生成模拟值 */
    _mockVal(prop, row) {
      var r = row % 3
      if (/name$|姓名/i.test(prop)) return ['张三', '李四', '王五'][r]
      if (/dept|部门/i.test(prop)) return ['技术部', '产品部', '设计部'][r]
      if (/salary|工资|price|金额|money|cost|费用|total|合计/i.test(prop)) return [15000, 12000, 10000][r]
      if (/date$|日期|时间|time/i.test(prop)) return ['2024-01-15', '2024-02-20', '2024-03-10'][r]
      if (/age|年龄/i.test(prop)) return [28, 32, 25][r]
      if (/num|数量|count/i.test(prop)) return [100, 200, 150][r]
      if (/remark|备注|desc|描述/i.test(prop)) return ['优秀', '良好', '合格'][r]
      if (/status|状态/i.test(prop)) return ['进行中', '已完成', '未开始'][r]
      if (/progress|进度/i.test(prop)) return ['75%', '100%', '45%'][r]
      if (/phone|电话|tel|手机/i.test(prop)) return ['13800001111', '13800002222', '13800003333'][r]
      if (/email|邮箱/i.test(prop)) return ['zhang@test.com', 'li@test.com', 'wang@test.com'][r]
      if (/address|地址/i.test(prop)) return ['北京市朝阳区', '上海市浦东新区', '广州市天河区'][r]
      if (/type|类型/i.test(prop)) return ['A类', 'B类', 'C类'][r]
      if (/level|等级|级别/i.test(prop)) return ['高级', '中级', '初级'][r]
      if (/leader|负责人|manager/i.test(prop)) return ['张三', '李四', '王五'][r]
      return ['数据A', '数据B', '数据C'][r]
    },

    // ---------- 预览导出 ----------

    previewExport() {
      if (!this.validate()) return
      exportExcel({
        headers: this.buildHeaders(),
        data: this.buildSampleData(),
        sheetName: this.sheetName,
        fileName: this.fileName,
        colWidths: this.buildColWidths(),
        headerRowHeight: this.headerRowHeight,
        dataRowHeight: this.dataRowHeight,
        headerStyle: this.buildHeaderStyle(),
        cellStyle: this.buildCellStyle(),
        colStyles: this.buildColStyles()
      })
      this.tip('已导出预览 Excel，请查看下载文件')
    },

    // ---------- 生成代码 ----------

    generateCode() {
      if (!this.validate()) return

      var headersStr = this._js(this.buildHeaders())
      var colWidthsStr = this._js(this.buildColWidths())
      var headerStyleStr = this._js(this.buildHeaderStyle())
      var cellStyleStr = this._js(this.buildCellStyle())
      var colStylesStr = this._js(this.buildColStyles())
      var mockDataStr = this._js(this.buildSampleData())

      this.code =
`<template>
  <div>
    <ExcelExport
      ref="excelExport"
      :headers="headers"
      :data="tableData"
      file-name="${this.fileName}"
      sheet-name="${this.sheetName}"
      :col-widths="${colWidthsStr}"
      :header-row-height="${this.headerRowHeight}"
      :data-row-height="${this.dataRowHeight}"
      :header-style="headerStyle"
      :cell-style="cellStyle"
      :col-styles="colStyles"
      @export-success="onSuccess"
      @export-error="onError"
    >
      <button type="button">导出 Excel</button>
    </ExcelExport>
  </div>
</template>

<script>
import ExcelExport from '@/components/ExcelExport/ExcelExport.vue'

export default {
  components: { ExcelExport },
  data() {
    return {
      headers: ${headersStr},
      tableData: [],
      headerStyle: ${headerStyleStr},
      cellStyle: ${cellStyleStr},
      colStyles: ${colStylesStr}
    }
  },
  created() {
    this.fetchList()
  },
  methods: {
    /** 获取列表数据 */
    async fetchList() {
      try {
        // ========== 正式使用：替换为真实接口 ==========
        // const res = await this.$http.get('/api/xxx/list', {
        //   params: this.queryParams
        // })
        // this.tableData = res.data.list || res.data || []
        // ========== 下面是模拟数据，正式使用时删除 ==========

        this.tableData = ${mockDataStr}

      } catch (err) {
        console.error('获取数据失败：', err)
      }
    },
    onSuccess() {
      console.log('导出成功')
    },
    onError(err) {
      console.error('导出失败：', err)
    }
  }
}
<\/script>`
      this.tip('代码已生成，点击复制按钮即可使用')
    },

    // ---------- JS 对象序列化（key 不加引号） ----------

    _js(val, depth) {
      depth = depth || 0
      if (val === null || val === undefined) return 'null'
      if (typeof val === 'boolean') return String(val)
      if (typeof val === 'number') return String(val)
      if (typeof val === 'string') return "'" + val.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "'"

      var pad = this._sp(depth)
      var ip  = this._sp(depth + 1)

      if (Array.isArray(val)) {
        if (val.length === 0) return '[]'
        var simple = val.every(function(v) { return typeof v !== 'object' || v === null })
        if (simple) {
          return '[' + val.map(function(v) { return this._js(v, 0) }.bind(this)).join(', ') + ']'
        }
        var items = val.map(function(v) { return ip + this._js(v, depth + 1) }.bind(this))
        return '[\n' + items.join(',\n') + '\n' + pad + ']'
      }

      if (typeof val === 'object') {
        var keys = Object.keys(val)
        if (keys.length === 0) return '{}'
        var entries = keys.map(function(k) {
          var key = /^[a-zA-Z_$][a-zA-Z0-9_$]*$/.test(k) ? k : "'" + k + "'"
          return ip + key + ': ' + this._js(val[k], depth + 1)
        }.bind(this))
        return '{\n' + entries.join(',\n') + '\n' + pad + '}'
      }
      return String(val)
    },

    _sp(n) {
      var s = ''
      for (var i = 0; i < n * 2; i++) s += ' '
      return s
    },

    // ---------- 校验 ----------

    validate() {
      var empty = this.columns.some(function(c) { return !c.label || !c.prop })
      if (empty) {
        this.tip('请填写所有列的中文名和属性名', 'error')
        return false
      }
      return true
    },

    // ---------- 复制代码 ----------

    copyCode() {
      var self = this
      if (navigator.clipboard) {
        navigator.clipboard.writeText(this.code).then(function() {
          self.copyLabel = '已复制 ✓'
          setTimeout(function() { self.copyLabel = '复制代码' }, 2000)
        }).catch(function() {
          self.tip('复制失败，请手动选择代码复制', 'error')
        })
      } else {
        try {
          var ta = document.createElement('textarea')
          ta.value = this.code
          document.body.appendChild(ta)
          ta.select()
          document.execCommand('copy')
          document.body.removeChild(ta)
          this.copyLabel = '已复制 ✓'
          setTimeout(function() { self.copyLabel = '复制代码' }, 2000)
        } catch (e) {
          this.tip('复制失败，请手动选择代码复制', 'error')
        }
      }
    },

    // ---------- Toast ----------

    tip(msg, type) {
      var self = this
      type = type || 'success'
      if (this._toastTimer) clearTimeout(this._toastTimer)
      this.toast = { show: true, msg: msg, type: type }
      this._toastTimer = setTimeout(function() { self.toast.show = false }, 3000)
    }
  }
}
</script>

<style scoped>
.gen-page { min-height: 100vh; background: #f0f2f5; }

.gen-header {
  background: linear-gradient(135deg, #11998e, #38ef7d);
  color: #fff; padding: 20px 24px; text-align: center;
}
.gen-header h1 { font-size: 26px; margin-bottom: 6px; }
.gen-header p  { font-size: 14px; opacity: .85; }

.gen-body { max-width: 1020px; margin: 0 auto; padding: 24px 16px; }

/* ---- Section ---- */
.section {
  background: #fff; border-radius: 10px;
  box-shadow: 0 2px 10px rgba(0,0,0,.05);
  padding: 20px 24px; margin-bottom: 20px;
}
.section h2 {
  font-size: 16px; font-weight: 600; margin-bottom: 14px;
  padding-bottom: 10px; border-bottom: 1px solid #f0f0f0;
}

/* ---- Column Table ---- */
.table-scroll { overflow-x: auto; }
.col-table {
  width: 100%; border-collapse: collapse;
  font-size: 13px; min-width: 720px;
}
.col-table th {
  background: #f7f8fa; font-weight: 600; text-align: left;
  padding: 8px 6px; border-bottom: 2px solid #e4e7ed; white-space: nowrap;
}
.col-table td { padding: 5px 4px; border-bottom: 1px solid #f0f0f0; }
.col-table input, .col-table select {
  width: 100%; padding: 6px 8px; border: 1px solid #dcdfe6;
  border-radius: 4px; font-size: 13px; outline: none;
}
.col-table input:focus, .col-table select:focus { border-color: #409eff; }
.col-table input[type="checkbox"] { width: 16px; height: 16px; cursor: pointer; accent-color: #409eff; }
td.center, th.center { text-align: center; }

.btn-x {
  background: none; border: none; color: #f56c6c;
  font-size: 18px; cursor: pointer; padding: 2px 6px; border-radius: 4px;
}
.btn-x:hover { background: #fef0f0; }
.btn-x:disabled { color: #ddd; cursor: not-allowed; }

.btn-add {
  margin-top: 10px; padding: 7px 18px; background: #f0f9eb; color: #67c23a;
  border: 1px dashed #b3e19d; border-radius: 4px; cursor: pointer; font-size: 13px;
}
.btn-add:hover { background: #e1f3d8; }

/* ---- Grid Form ---- */
.grid4 {
  display: grid; grid-template-columns: 110px 1fr 110px 1fr;
  gap: 10px 14px; align-items: center;
}
.grid4 label {
  font-size: 13px; color: #606266; text-align: right; white-space: nowrap;
}
.grid4 input, .grid4 select {
  padding: 7px 10px; border: 1px solid #dcdfe6; border-radius: 4px;
  font-size: 13px; outline: none;
}
.grid4 input:focus, .grid4 select:focus { border-color: #409eff; }
.color-row { display: flex; align-items: center; gap: 8px; }
.color-row input[type="color"] {
  width: 36px; height: 30px; border: 1px solid #dcdfe6;
  border-radius: 4px; cursor: pointer; padding: 2px;
}
.color-row span { font-size: 12px; color: #999; font-family: monospace; }

/* ---- Action Bar ---- */
.action-bar { display: flex; justify-content: center; gap: 14px; margin-bottom: 20px; }
.btn {
  padding: 11px 30px; border: none; border-radius: 8px;
  font-size: 15px; font-weight: 500; cursor: pointer; transition: all .25s;
}
.btn-ghost {
  background: #fff; color: #409eff; border: 2px solid #409eff;
}
.btn-ghost:hover { background: #ecf5ff; }
.btn-main {
  background: linear-gradient(135deg, #11998e, #38ef7d);
  color: #fff; box-shadow: 0 3px 12px rgba(17,153,142,.3);
}
.btn-main:hover { transform: translateY(-1px); box-shadow: 0 5px 16px rgba(17,153,142,.4); }

/* ---- Code ---- */
.code-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; }
.code-head h2 { margin: 0; padding: 0; border: none; }
.btn-copy {
  padding: 5px 14px; background: #409eff; color: #fff;
  border: none; border-radius: 4px; cursor: pointer; font-size: 13px;
}
.btn-copy:hover { background: #66b1ff; }
.code-block {
  background: #1e1e1e; color: #d4d4d4; border-radius: 8px;
  padding: 20px; font-size: 13px; line-height: 1.6;
  overflow: auto; max-height: 520px;
  font-family: Consolas, Monaco, 'Courier New', monospace;
  white-space: pre;
}

/* ---- Toast ---- */
.toast {
  position: fixed; top: 20px; right: 20px; padding: 12px 24px;
  border-radius: 8px; color: #fff; font-size: 14px; z-index: 9999;
  box-shadow: 0 4px 14px rgba(0,0,0,.15);
}
.toast.success { background: #67c23a; }
.toast.error   { background: #f56c6c; }
.slide-enter-active, .slide-leave-active { transition: all .3s ease; }
.slide-enter, .slide-leave-to { transform: translateX(100px); opacity: 0; }
</style>
