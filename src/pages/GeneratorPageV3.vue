<template>
  <div class="gen-page">
    <transition name="slide">
      <div v-if="toast.show" :class="['toast', toast.type]">{{ toast.msg }}</div>
    </transition>

    <header class="gen-header">
      <h1>ExcelExport 代码生成器 V3</h1>
      <p>拖拽排序 · 多级表头合并 · 自定义单元格文本 · AJAX 数据模式</p>
    </header>

    <div class="gen-body">

      <!-- ========== 1. 列配置（可拖拽） ========== -->
      <section class="section">
        <div class="section-head-row">
          <h2>1. 列配置 <span class="hint">拖拽 ≡ 手柄交换列顺序</span></h2>
          <select v-model="currentTemplate" @change="applyTemplate" class="template-select">
            <option value="">-- 选择模板 --</option>
            <optgroup label="内置模板">
              <option v-for="t in builtInTemplates" :key="t.id" :value="t.id">{{ t.name }}</option>
            </optgroup>
            <optgroup v-if="customTemplates.length" label="自定义模板">
              <option v-for="t in customTemplates" :key="t.id" :value="t.id">{{ t.name }}</option>
            </optgroup>
          </select>
          <button class="btn btn-ghost btn-sm" @click="showTemplatePanel = !showTemplatePanel">{{ showTemplatePanel ? '收起管理' : '管理模板' }}</button>
        </div>

        <!-- 模板管理面板 -->
        <div v-if="showTemplatePanel" class="tpl-panel">
          <div class="tpl-actions">
            <button v-if="activeCustomTemplateId" class="btn-import" @click="saveAsTemplate" style="margin-right:8px">保存修改到当前模板</button>
            <button class="btn-import" @click="saveAsNewTemplate">+ 保存为新模板</button>
          </div>
          <div class="tpl-section">
            <div class="tpl-section-title">内置模板</div>
            <div v-for="t in builtInTemplates" :key="t.id" class="tpl-row" :class="{ 'tpl-active': currentTemplate === t.id }">
              <span class="tpl-name">{{ t.name }}</span>
              <span class="tpl-tag tpl-builtin">内置</span>
              <button class="tpl-btn" @click="useTemplate(t.id)">使用</button>
            </div>
          </div>
          <div v-if="customTemplates.length" class="tpl-section">
            <div class="tpl-section-title">自定义模板</div>
            <div v-for="t in customTemplates" :key="t.id" class="tpl-row" :class="{ 'tpl-active': activeCustomTemplateId === t.id }">
              <span class="tpl-name">{{ t.name }}</span>
              <span class="tpl-tag tpl-custom">自定义</span>
              <button class="tpl-btn" @click="useTemplate(t.id)">使用</button>
              <button class="tpl-btn tpl-btn-warn" @click="renameTemplate(t.id)">改名</button>
              <button class="tpl-btn tpl-btn-danger" @click="deleteTemplate(t.id)">删除</button>
            </div>
          </div>
          <div v-else class="tpl-empty">暂无自定义模板</div>
        </div>
        <div class="table-scroll">
          <table class="col-table">
            <thead>
              <tr>
                <th style="width:28px"></th>
                <th style="width:28px">#</th>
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
              <tr v-for="(col, i) in columns" :key="col._id"
                  draggable="true"
                  :class="{ dragging: dragIdx === i, 'drop-above': dropIdx === i && dragIdx !== i }"
                  @dragstart="onDragStart(i, $event)"
                  @dragover.prevent="onDragOver(i, $event)"
                  @drop="onDrop(i)"
                  @dragend="onDragEnd()">
                <td class="grip center">≡</td>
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
        <div class="import-bar">
          <button class="btn-import" @click="$refs.excelFile.click()">从 Excel 导入（A列=中文名，B列=属性名）</button>
          <input ref="excelFile" type="file" accept=".xlsx,.xls,.csv" @change="onExcelImport" style="display:none" />
        </div>
        <div class="rh-row">
          <label class="rh-label">叶子行行高(pt)</label>
          <input v-model.number="leafRowHeight" type="number" min="10" max="100" placeholder="默认" class="rh-input" />
          <span class="rh-hint" v-if="!leafRowHeight">默认 {{ headerRowHeight }}pt</span>
        </div>
      </section>

      <!-- ========== 2. 表头合并配置 ========== -->
      <section class="section">
        <h2>2. 表头合并 <span class="hint">添加父级行来合并多列，最后一行由上方列配置自动生成</span></h2>

        <div v-if="parentRows.length === 0" class="empty-hint">
          当前为单行表头（无合并），点击下方按钮添加父级行
        </div>

        <div v-for="(row, ri) in parentRows" :key="row._id" class="parent-row-card">
          <div class="parent-row-head">
            <span class="row-tag">第 {{ ri + 1 }} 行（父级）</span>
            <label class="rh-label">行高(pt)</label>
            <input v-model.number="row.rowHeight" type="number" min="10" max="100" placeholder="默认" class="rh-input" />
            <span class="rh-hint" v-if="!row.rowHeight">默认 {{ headerRowHeight }}pt</span>
            <button class="btn-x" @click="removeParentRow(ri)">删除此行</button>
          </div>
          <div v-for="(cell, ci) in row.cells" :key="cell._id" class="group-cell">
            <input v-model="cell.label" placeholder="合并标题" class="g-label" />
            <select v-model.number="cell.colStart" class="g-sel" @change="onCellRangeChange(ri, ci)">
              <option v-for="o in colOpts" :key="'s'+o.v" :value="o.v">{{ o.t }}</option>
            </select>
            <span class="g-arrow">→</span>
            <select v-model.number="cell.colEnd" class="g-sel" @change="onCellRangeChange(ri, ci)">
              <option v-for="o in colOpts" :key="'e'+o.v" :value="o.v">{{ o.t }}</option>
            </select>
            <label class="g-rs-label">跨行</label>
            <input v-model.number="cell.rowspan" type="number" min="1" :max="parentRows.length + 1" class="g-rs" />
            <button class="btn-x" @click="removeGroupCell(ri, ci)">×</button>
          </div>
          <!-- 单元格样式（可折叠） -->
          <button class="btn-toggle-style" @click="toggleStyleRow(ri)">{{ styleRowOpen[ri] ? '收起样式 ▲' : '展开样式 ▼' }}</button>
          <template v-if="styleRowOpen[ri]">
          <div v-for="(cell, ci) in row.cells" :key="'st'+cell._id" class="group-cell-style">
            <label class="gs-tag">列宽</label>
            <input v-model.number="cell.style.width" type="number" min="4" max="60" class="gs-inp gs-w" />
            <label class="gs-tag">对齐</label>
            <select v-model="cell.style.align" class="gs-inp gs-sel">
              <option value="">默认</option>
              <option value="left">左对齐</option>
              <option value="center">居中</option>
              <option value="right">右对齐</option>
            </select>
            <label class="gs-tag">字体</label>
            <select v-model="cell.style.font" class="gs-inp gs-sel">
              <option value="">默认</option>
              <option v-for="f in fonts" :key="f" :value="f">{{ f }}</option>
            </select>
            <label class="gs-tag">字号</label>
            <input v-model.number="cell.style.fontSize" type="number" min="8" max="36" class="gs-inp gs-fs" />
            <label class="gs-tag">加粗</label>
            <input v-model="cell.style.bold" type="checkbox" class="gs-ck" />
          </div>
          </template>
          <button class="btn-add-sm" @click="addGroupCell(ri)">+ 添加分组</button>
        </div>

        <button class="btn-add" @click="addParentRow">+ 添加父级行</button>

        <!-- 预览表头 -->
        <div v-if="previewGrid.length > 0" class="preview-wrap">
          <div class="preview-title">表头预览</div>
          <table class="preview-table">
            <tr v-for="(row, ri) in previewGrid" :key="ri">
              <template v-for="(cell, ci) in row">
                <th v-if="cell && cell._origin" :key="ci"
                    :colspan="cell._cs" :rowspan="cell._rs"
                    :style="getPreviewCellStyle(cell)"
                    @dblclick="startEditCell(cell)"
                    :class="{ 'cell-editable': true, 'cell-editing': editingCell === cell }">
                  <template v-if="editingCell === cell">
                    <input class="inline-edit-input"
                           v-model="editingText"
                           @blur="finishEditCell(cell)"
                           @keyup.enter="finishEditCell(cell)"
                           @keyup.escape="cancelEditCell"
                           ref="inlineEditInput"
                           />
                  </template>
                  <template v-else>{{ cell.label }}</template>
                </th>
              </template>
            </tr>
          </table>
        </div>
      </section>

      <!-- ========== 3. 全局样式 ========== -->
      <section class="section">
        <h2>3. 全局样式</h2>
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

      <!-- ========== 4. 操作 ========== -->
      <div class="action-bar">
        <button class="btn btn-ghost" @click="toggleDataPreview">{{ showDataPreview ? '收起预览' : '页面内预览' }}</button>
        <button class="btn btn-ghost" @click="previewExport">导出 Excel</button>
        <button class="btn btn-main" @click="generateCode">生成 Vue2 代码</button>
        <span style="flex:1"></span>
        <button class="btn btn-ghost" @click="exportConfigJson">导出配置</button>
        <button class="btn btn-ghost" @click="$refs.configFile.click()">导入配置</button>
        <input ref="configFile" type="file" accept=".json" @change="importConfigJson" style="display:none" />
        <button class="btn btn-ghost" style="color:#f56c6c;border-color:#f56c6c" @click="undoAction" :disabled="undoStack.length === 0">撤销</button>
        <button class="btn btn-ghost" style="color:#f56c6c;border-color:#f56c6c" @click="resetConfig">重置</button>
      </div>

      <!-- ========== 4.5 数据预览 ========== -->
      <section v-if="showDataPreview" class="section">
        <div class="preview-title" style="margin-bottom:10px">完整预览（表头 + 模拟数据）</div>
        <div class="preview-scroll">
          <table class="preview-table full-preview-table">
            <tr v-for="(row, ri) in previewGrid" :key="'h'+ri">
              <template v-for="(cell, ci) in row">
                <th v-if="cell && cell._origin" :key="ci"
                    :colspan="cell._cs" :rowspan="cell._rs"
                    :style="getPreviewCellStyle(cell)">
                  {{ cell.label }}
                </th>
              </template>
            </tr>
            <tr v-for="(row, ri) in sampleData" :key="'d'+ri">
              <td v-for="col in columns" :key="col._id" :style="getDataCellStyle(col)">{{ row[col.prop] }}</td>
            </tr>
          </table>
        </div>
      </section>

      <!-- ========== 5. 生成代码 ========== -->
      <section v-if="code" class="section">
        <div class="code-head">
          <h2>生成的 Vue2 代码</h2>
          <button class="btn-copy" @click="copyCode">{{ copyLabel }}</button>
        </div>
        <pre class="code-block"><code v-html="highlightedCode"></code></pre>
      </section>
    </div>
  </div>
</template>

<script>
import { exportExcel } from '@/components/ExcelExport/excelUtils'
import XLSX from 'xlsx-js-style'

var _uid = 0
function uid(prefix) { return (prefix || 'id') + (++_uid) }

export default {
  name: 'GeneratorPageV3',

  data() {
    return {
      toast: { show: false, msg: '', type: 'success' },
      copyLabel: '复制代码',
      code: '',

      // 页面内预览
      showDataPreview: false,

      // 模板
      currentTemplate: '',
      activeCustomTemplateId: '',  // 当前正在编辑的自定义模板ID
      showTemplatePanel: false,
      styleRowOpen: {},
      builtInTemplates: [
        { id: 'salary', name: '员工薪资表' },
        { id: 'attendance', name: '考勤统计表' },
        { id: 'sales', name: '销售报表' },
        { id: 'project', name: '项目进度表' },
        { id: 'student', name: '学生成绩表' }
      ],
      customTemplates: [],

      // 内联编辑状态
      editingCell: null,
      editingText: '',

      // 撤销栈
      undoStack: [],


      // 拖拽状态
      dragIdx: null,
      dropIdx: null,

      fonts: ['微软雅黑', '宋体', '黑体', '楷体', '仿宋', 'Arial', 'Times New Roman', 'Calibri'],
      alignOpts: [
        { v: 'left', t: '左对齐' },
        { v: 'center', t: '居中' },
        { v: 'right', t: '右对齐' }
      ],

      // ---- 列配置（leaf 级，支持拖拽排序） ----
      columns: [
        { _id: uid('c'), label: '姓名', prop: 'name', width: 12, align: 'left', font: '微软雅黑', fontSize: 11, bold: false },
        { _id: uid('c'), label: '部门', prop: 'department', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
        { _id: uid('c'), label: '基本工资', prop: 'baseSalary', width: 14, align: 'right', font: 'Arial', fontSize: 12, bold: false },
        { _id: uid('c'), label: '备注', prop: 'remark', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false }
      ],

      // ---- 父级表头行（多级合并） ----
      parentRows: [],

      // ---- 叶子行行高（null=使用全局 headerRowHeight） ----
      leafRowHeight: null,

      // ---- 全局样式 ----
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

  computed: {
    // 列选项（供父级行选择起始/结束列）
    colOpts() {
      return this.columns.map(function(c, i) {
        return { v: i, t: (c.label || '列' + (i + 1)) + ' (' + (c.prop || '') + ')' }
      })
    },

    // 预览网格（含 colspan/rowspan 的完整二维结构）
    previewGrid() {
      var headers = this.buildHeaders()
      if (!headers || headers.length === 0) return []

      var totalCols = this.columns.length
      var totalRows = headers.length
      var grid = []

      for (var r = 0; r < totalRows; r++) {
        grid[r] = []
        for (var c = 0; c < totalCols; c++) {
          grid[r][c] = null
        }
      }

      headers.forEach(function(row, ri) {
        var colIdx = 0
        row.forEach(function(cell) {
          while (colIdx < totalCols && grid[ri][colIdx] !== null) colIdx++
          if (colIdx >= totalCols) return // 越界保护
          var cs = cell.colspan || 1
          var rs = cell.rowspan || 1
          grid[ri][colIdx] = {
            label: cell.label || '',
            _cs: cs, _rs: rs, _origin: true,
            _row: ri, _col: colIdx
          }
          for (var dr = 0; dr < rs; dr++) {
            for (var dc = 0; dc < cs; dc++) {
              if (dr === 0 && dc === 0) continue
              if (ri + dr < totalRows && colIdx + dc < totalCols) {
                grid[ri + dr][colIdx + dc] = { _occupied: true }
              }
            }
          }
          colIdx += cs
        })
      })

      return grid
    },

    sampleData() {
      if (!this.showDataPreview) return []
      return this.buildSampleData()
    },

    highlightedCode() {
      if (!this.code) return ''
      // 先 HTML 转义
      var s = this.code.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      // 字符串（单引号）
      s = s.replace(/'([^'\\]*(\\.[^'\\]*)*)'/g, '<span class="hl-str">\'$1\'</span>')
      // 注释
      s = s.replace(/(\/\/[^\n]*)/g, '<span class="hl-cmt">$1</span>')
      // 关键字
      var kw = '\\b(template|script|style|import|from|export|default|components|data|created|methods|return|var|const|let|function|async|await|try|catch|if|else|for|new|this|true|false|null|undefined|console)\\b'
      s = s.replace(new RegExp(kw, 'g'), '<span class="hl-kw">$1</span>')
      // HTML 标签名
      s = s.replace(/(&lt;\/?)([\w-]+)/g, '$1<span class="hl-tag">$2</span>')
      return s
    }
  },

  mounted() {
    this._toastTimer = null
    this._loadConfig()
    this._loadCustomTemplates()
  },

  watch: {
    // 深度监听配置变化，自动保存到 localStorage
    columns: { handler() { this._saveConfig() }, deep: true },
    parentRows: { handler() { this._saveConfig() }, deep: true },
    fileName() { this._saveConfig() },
    sheetName() { this._saveConfig() },
    headerRowHeight() { this._saveConfig() },
    dataRowHeight() { this._saveConfig() },
    headerFont() { this._saveConfig() },
    headerFontSize() { this._saveConfig() },
    headerAlign() { this._saveConfig() },
    headerBgColor() { this._saveConfig() },
    dataFont() { this._saveConfig() },
    dataFontSize() { this._saveConfig() },
    dataAlign() { this._saveConfig() },
    leafRowHeight() { this._saveConfig() },
    activeCustomTemplateId() { this._saveConfig() },
    currentTemplate() { this._saveConfig() }
  },

  methods: {

    // ==================== 撤销 ====================

    _pushUndo() {
      this.undoStack.push(JSON.stringify({ columns: this.columns, parentRows: this.parentRows }))
      if (this.undoStack.length > 30) this.undoStack.shift()
    },

    undoAction() {
      if (this.undoStack.length === 0) return
      var snap = JSON.parse(this.undoStack.pop())
      this.columns = snap.columns
      this.parentRows = snap.parentRows
      this.tip('已撤销')
    },

    // ==================== 列操作 ====================

    addCol() {
      this.columns.push({
        _id: uid('c'), label: '', prop: '', width: 12, align: 'center',
        font: this.dataFont, fontSize: this.dataFontSize, bold: false
      })
    },
    removeCol(i) {
      if (this.columns.length <= 1) return
      this._pushUndo()
      this.columns.splice(i, 1)
      // 同步修正父级行中的列索引
      this.parentRows.forEach(function(row) {
        for (var ci = row.cells.length - 1; ci >= 0; ci--) {
          var cell = row.cells[ci]
          if (i < cell.colStart) {
            cell.colStart--
            cell.colEnd--
          } else if (i > cell.colEnd) {
            // 不受影响
          } else {
            // i 在 [colStart, colEnd] 内：收缩范围
            cell.colEnd--
            // 如果范围空了就删除该分组
            if (cell.colStart > cell.colEnd) {
              row.cells.splice(ci, 1)
            }
          }
        }
      })
    },

    toggleDataPreview() {
      this.showDataPreview = !this.showDataPreview
    },

    applyTemplate() {
      var id = this.currentTemplate
      if (!id) return
      this.useTemplate(id)
    },

    useTemplate(id) {
      this._pushUndo()
      this.currentTemplate = id
      // 先查自定义模板
      var custom = this.customTemplates.find(function(t) { return t.id === id })
      if (custom) {
        this.columns = JSON.parse(JSON.stringify(custom.data.columns))
        this.parentRows = JSON.parse(JSON.stringify(custom.data.parentRows))
        if (custom.data.fileName) this.fileName = custom.data.fileName
        if (custom.data.sheetName) this.sheetName = custom.data.sheetName
        this.activeCustomTemplateId = id
        this.tip('已加载模板：' + custom.name)
        return
      }
      // 再查内置模板
      this.activeCustomTemplateId = ''
      var tpl = this._getTemplateData(id)
      this.columns = tpl.columns
      this.parentRows = tpl.parentRows
      this.fileName = tpl.fileName
      this.sheetName = tpl.sheetName
      var name = this.builtInTemplates.find(function(t) { return t.id === id })
      this.tip('已加载模板：' + (name ? name.name : id))
    },

    saveAsTemplate() {
      // 保存修改到当前已选中的自定义模板（不弹框，直接覆盖更新）
      var activeId = this.activeCustomTemplateId
      if (!activeId) {
        this.tip('当前没有选中的自定义模板', 'error')
        return
      }
      var existing = this.customTemplates.find(function(t) { return t.id === activeId })
      if (!existing) {
        this.activeCustomTemplateId = ''
        this.tip('模板不存在，已被删除', 'error')
        return
      }
      existing.data = {
        columns: JSON.parse(JSON.stringify(this.columns)),
        parentRows: JSON.parse(JSON.stringify(this.parentRows)),
        fileName: this.fileName,
        sheetName: this.sheetName
      }
      this._saveCustomTemplates()
      this.tip('已更新模板：' + existing.name)
    },

    saveAsNewTemplate() {
      // 保存为新模板（弹框输入名称）
      var name = prompt('请输入模板名称：')
      if (!name || !name.trim()) return
      name = name.trim()
      var newId = 'custom_' + Date.now()
      this.customTemplates.push({
        id: newId,
        name: name,
        data: {
          columns: JSON.parse(JSON.stringify(this.columns)),
          parentRows: JSON.parse(JSON.stringify(this.parentRows)),
          fileName: this.fileName,
          sheetName: this.sheetName
        }
      })
      this.activeCustomTemplateId = newId
      this.currentTemplate = newId
      this._saveCustomTemplates()
      this.tip('已保存新模板：' + name)
    },

    renameTemplate(id) {
      var tpl = this.customTemplates.find(function(t) { return t.id === id })
      if (!tpl) return
      var name = prompt('请输入新名称：', tpl.name)
      if (!name || !name.trim()) return
      tpl.name = name.trim()
      this._saveCustomTemplates()
      this.tip('已改名')
    },

    deleteTemplate(id) {
      var tpl = this.customTemplates.find(function(t) { return t.id === id })
      if (!tpl) return
      if (!confirm('确认删除模板"' + tpl.name + '"？')) return
      this.customTemplates = this.customTemplates.filter(function(t) { return t.id !== id })
      if (this.activeCustomTemplateId === id) this.activeCustomTemplateId = ''
      this._saveCustomTemplates()
      this.tip('已删除模板：' + tpl.name)
    },

    _saveCustomTemplates() {
      try {
        localStorage.setItem('gen3_custom_templates', JSON.stringify(this.customTemplates))
      } catch (e) { /* ignore */ }
    },

    _loadCustomTemplates() {
      try {
        var raw = localStorage.getItem('gen3_custom_templates')
        if (raw) this.customTemplates = JSON.parse(raw)
      } catch (e) { /* ignore */ }
    },

    _getTemplateData(id) {
      var T = {
        salary: {
          fileName: '员工薪资表',
          columns: [
            { _id: uid('c'), label: '姓名', prop: 'name', width: 12, align: 'left', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '部门', prop: 'department', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '基本工资', prop: 'baseSalary', width: 14, align: 'right', font: 'Arial', fontSize: 12, bold: false },
            { _id: uid('c'), label: '绩效奖金', prop: 'bonus', width: 14, align: 'right', font: 'Arial', fontSize: 12, bold: false },
            { _id: uid('c'), label: '合计', prop: 'total', width: 14, align: 'right', font: 'Arial', fontSize: 12, bold: true },
            { _id: uid('c'), label: '备注', prop: 'remark', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false }
          ],
          parentRows: [{
            _id: uid('p'), rowHeight: null,
            cells: [
              { _id: uid('g'), label: '员工信息', colStart: 0, colEnd: 1, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '薪资详情', colStart: 2, colEnd: 4, rowspan: 1, style: { width: 14, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '备注', colStart: 5, colEnd: 5, rowspan: 2, style: { width: 10, align: 'center', font: '', fontSize: 0, bold: false } }
            ]
          }]
        },
        attendance: {
          fileName: '考勤统计表',
          columns: [
            { _id: uid('c'), label: '姓名', prop: 'name', width: 12, align: 'left', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '应出勤', prop: 'totalDays', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '实出勤', prop: 'actualDays', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '迟到', prop: 'late', width: 8, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '早退', prop: 'early', width: 8, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '请假', prop: 'leave', width: 8, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '加班(h)', prop: 'overtime', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false }
          ],
          parentRows: [{
            _id: uid('p'), rowHeight: null,
            cells: [
              { _id: uid('g'), label: '员工', colStart: 0, colEnd: 0, rowspan: 2, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '出勤', colStart: 1, colEnd: 2, rowspan: 1, style: { width: 10, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '异常', colStart: 3, colEnd: 5, rowspan: 1, style: { width: 8, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '加班', colStart: 6, colEnd: 6, rowspan: 2, style: { width: 10, align: 'center', font: '', fontSize: 0, bold: false } }
            ]
          }]
        },
        sales: {
          fileName: '销售报表',
          columns: [
            { _id: uid('c'), label: '区域', prop: 'region', width: 12, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '线上Q1', prop: 'onlineQ1', width: 12, align: 'right', font: 'Arial', fontSize: 11, bold: false },
            { _id: uid('c'), label: '线上Q2', prop: 'onlineQ2', width: 12, align: 'right', font: 'Arial', fontSize: 11, bold: false },
            { _id: uid('c'), label: '线下Q1', prop: 'offlineQ1', width: 12, align: 'right', font: 'Arial', fontSize: 11, bold: false },
            { _id: uid('c'), label: '线下Q2', prop: 'offlineQ2', width: 12, align: 'right', font: 'Arial', fontSize: 11, bold: false },
            { _id: uid('c'), label: '合计', prop: 'total', width: 14, align: 'right', font: 'Arial', fontSize: 12, bold: true }
          ],
          parentRows: [
            {
              _id: uid('p'), rowHeight: null,
              cells: [
                { _id: uid('g'), label: '区域', colStart: 0, colEnd: 0, rowspan: 3, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
                { _id: uid('g'), label: '线上销售', colStart: 1, colEnd: 2, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
                { _id: uid('g'), label: '线下销售', colStart: 3, colEnd: 4, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
                { _id: uid('g'), label: '合计', colStart: 5, colEnd: 5, rowspan: 3, style: { width: 14, align: 'center', font: 'Arial', fontSize: 0, bold: true } }
              ]
            },
            {
              _id: uid('p'), rowHeight: null,
              cells: [
                { _id: uid('g'), label: 'Q1', colStart: 1, colEnd: 1, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
                { _id: uid('g'), label: 'Q2', colStart: 2, colEnd: 2, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
                { _id: uid('g'), label: 'Q1', colStart: 3, colEnd: 3, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
                { _id: uid('g'), label: 'Q2', colStart: 4, colEnd: 4, rowspan: 1, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } }
              ]
            }
          ]
        },
        project: {
          fileName: '项目进度表',
          columns: [
            { _id: uid('c'), label: '项目名称', prop: 'project', width: 16, align: 'left', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '负责人', prop: 'leader', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '开始日期', prop: 'startDate', width: 12, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '结束日期', prop: 'endDate', width: 12, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '进度', prop: 'progress', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '状态', prop: 'status', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false }
          ],
          parentRows: []
        },
        student: {
          fileName: '学生成绩表',
          columns: [
            { _id: uid('c'), label: '姓名', prop: 'name', width: 12, align: 'left', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '语文', prop: 'chinese', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '数学', prop: 'math', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '英语', prop: 'english', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '物理', prop: 'physics', width: 10, align: 'center', font: '微软雅黑', fontSize: 11, bold: false },
            { _id: uid('c'), label: '总分', prop: 'total', width: 10, align: 'center', font: '微软雅黑', fontSize: 12, bold: true }
          ],
          parentRows: [{
            _id: uid('p'), rowHeight: null,
            cells: [
              { _id: uid('g'), label: '学生', colStart: 0, colEnd: 0, rowspan: 2, style: { width: 12, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '各科成绩', colStart: 1, colEnd: 4, rowspan: 1, style: { width: 10, align: 'center', font: '', fontSize: 0, bold: false } },
              { _id: uid('g'), label: '总分', colStart: 5, colEnd: 5, rowspan: 2, style: { width: 10, align: 'center', font: '', fontSize: 0, bold: true } }
            ]
          }]
        }
      }
      return T[id] || { columns: [], parentRows: [], fileName: '导出文件', sheetName: 'Sheet1' }
    },

    // ==================== 导入列配置 ====================

    /** 从 Excel 文件导入列配置（第1列=中文名，第2列=属性名，每行一列） */
    onExcelImport(e) {
      var file = e.target.files[0]
      if (!file) return
      var self = this
      var reader = new FileReader()
      reader.onload = function(ev) {
        try {
          self._pushUndo()
          var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' })
          var ws = wb.Sheets[wb.SheetNames[0]]
          var aoa = XLSX.utils.sheet_to_json(ws, { header: 1 })
          if (!aoa || aoa.length === 0) { self.tip('Excel 文件为空', 'error'); return }

          self.columns = aoa.map(function(row, i) {
            var label = String(row[0] || '').trim()
            var prop = String(row[1] || '').trim() || self._autoProp(label, i)
            return {
              _id: uid('c'),
              label: label,
              prop: prop,
              width: 12, align: 'center',
              font: self.dataFont, fontSize: self.dataFontSize, bold: false
            }
          }).filter(function(c) { return c.label })

          if (self.columns.length === 0) {
            self.columns.push({ _id: uid('c'), label: '', prop: '', width: 12, align: 'center', font: self.dataFont, fontSize: self.dataFontSize, bold: false })
          }
          self.tip('已从 Excel 导入 ' + self.columns.length + ' 列')
        } catch (err) {
          self.tip('Excel 解析失败：' + err.message, 'error')
        }
        e.target.value = ''
      }
      reader.readAsArrayBuffer(file)
    },

    /** 根据中文名自动推导英文属性名 */
    _autoProp(label, idx) {
      var map = {
        '姓名': 'name', '名称': 'name', '名字': 'name', '员工姓名': 'name', '学生姓名': 'name',
        '部门': 'department', '科室': 'department', '单位': 'department',
        '性别': 'gender',
        '年龄': 'age',
        '电话': 'phone', '手机': 'phone', '联系方式': 'phone', '手机号': 'phone',
        '邮箱': 'email', '邮件': 'email',
        '地址': 'address', '住址': 'address',
        '备注': 'remark', '说明': 'remark', '描述': 'description',
        '状态': 'status',
        '类型': 'type', '分类': 'category',
        '等级': 'level', '级别': 'level',
        '日期': 'date', '时间': 'time',
        '金额': 'amount', '价格': 'price', '费用': 'cost',
        '数量': 'count', '编号': 'id', '序号': 'index',
        '进度': 'progress',
        '负责人': 'leader', '主管': 'manager',
        '学历': 'education', '学位': 'degree',
        '项目': 'project', '标题': 'title',
        '合计': 'total', '总计': 'total',
        '基本工资': 'baseSalary', '绩效奖金': 'bonus', '实发工资': 'realSalary',
        '工资': 'salary', '薪资': 'salary',
      }
      if (map[label]) return map[label]
      return 'col' + (idx + 1)
    },

    // ==================== 拖拽排序 ====================

    onDragStart(i, e) {
      this.dragIdx = i
      e.dataTransfer.effectAllowed = 'move'
      e.dataTransfer.setData('text/plain', String(i))
    },
    onDragOver(i, e) {
      e.dataTransfer.dropEffect = 'move'
      this.dropIdx = i
    },
    // 将旧索引映射到 splice(from,1) + splice(i,0,item) 后的新索引
    _remapIdx(idx, from, to) {
      if (from === to) return idx
      if (from < to) {
        // 向后拖：[from] 抽出后 from~to-1 的元素各前移1，然后插入 to 位置
        if (idx === from) return to
        if (idx > from && idx <= to) return idx - 1
        return idx
      } else {
        // 向前拖：[from] 抽出后 to~from-1 的元素各后移1，然后插入 to 位置
        if (idx === from) return to
        if (idx >= to && idx < from) return idx + 1
        return idx
      }
    },
    onDrop(i) {
      var from = this.dragIdx
      if (from !== null && from !== i) {
        var item = this.columns.splice(from, 1)[0]
        this.columns.splice(i, 0, item)
        // 用索引映射函数同步父级行引用
        var remap = this._remapIdx
        this.parentRows.forEach(function(row) {
          row.cells.forEach(function(cell) {
            cell.colStart = remap(cell.colStart, from, i)
            cell.colEnd = remap(cell.colEnd, from, i)
          })
        })
      }
      this.dragIdx = null
      this.dropIdx = null
    },
    onDragEnd() {
      this.dragIdx = null
      this.dropIdx = null
    },

    // ==================== 父级表头行 ====================

    addParentRow() {
      this.parentRows.push({ _id: uid('r'), cells: [], rowHeight: null })
    },
    removeParentRow(ri) {
      this._pushUndo()
      this.parentRows.splice(ri, 1)
    },
    addGroupCell(ri) {
      // 找到第一个未被任何分组覆盖的列
      var covered = new Set()
      this.parentRows[ri].cells.forEach(function(c) {
        for (var i = c.colStart; i <= c.colEnd; i++) covered.add(i)
      })
      var start = 0
      while (covered.has(start) && start < this.columns.length) start++
      if (start >= this.columns.length) start = 0 // 都覆盖了就从头开始

      this.parentRows[ri].cells.push({
        _id: uid('g'),
        label: this.columns[start].label,
        colStart: start,
        colEnd: start,
        rowspan: 1,
        style: { width: this.columns[start].width || 12, align: '', font: '', fontSize: 0, bold: false }
      })
    },
    removeGroupCell(ri, ci) {
      this._pushUndo()
      this.parentRows[ri].cells.splice(ci, 1)
    },

    toggleStyleRow(ri) {
      this.$set(this.styleRowOpen, ri, !this.styleRowOpen[ri])
    },

    /** 当用户修改起始列/结束列时，自动修正并回显列名 */
    onCellRangeChange(ri, ci) {
      var cell = this.parentRows[ri].cells[ci]
      // 确保 colStart <= colEnd
      if (cell.colStart > cell.colEnd) {
        cell.colEnd = cell.colStart
      }
      if (cell.colStart === cell.colEnd) {
        cell.label = this.columns[cell.colStart] ? this.columns[cell.colStart].label : ''
      }
    },

    // 双击开始内联编辑
    startEditCell(cell) {
      this.editingCell = cell
      this.editingText = cell.label
      this.$nextTick(function() {
        var inputs = this.$refs.inlineEditInput
        if (inputs) {
          var el = Array.isArray(inputs) ? inputs[0] : inputs
          el.focus()
          el.select()
        }
      }.bind(this))
    },
    finishEditCell(cell) {
      if (this.editingCell !== cell) return
      cell.label = this.editingText
      this._syncPreviewEdit(cell)
      this.editingCell = null
      this.editingText = ''
    },
    cancelEditCell() {
      this.editingCell = null
      this.editingText = ''
    },

    _syncPreviewEdit(editedCell) {
      var self = this
      var row = editedCell._row
      var col = editedCell._col
      var totalParentRows = this.parentRows.length

      // 利用 previewGrid 的精确坐标匹配父级行中的 cell
      this.parentRows.forEach(function(pRow, ri) {
        pRow.cells.forEach(function(cell) {
          var cs = cell.colEnd - cell.colStart + 1
          var rs = cell.rowspan || 1
          // 判断 (row, col) 是否落在该 cell 的 rowspan × colspan 范围内
          if (ri <= row && row < ri + rs && cell.colStart <= col && col < cell.colStart + cs) {
            cell.label = editedCell.label
          }
        })
      })

      // 如果是 leaf 行（最后一行），同步回 columns
      if (row === totalParentRows) {
        if (col < self.columns.length) {
          self.columns[col].label = editedCell.label
        }
      }
    },

    _isOccupied(ri, colIdx, currentRow, parentRows) {
      // 检查 (ri, colIdx) 是否被上方行的 rowspan 覆盖
      for (var k = 0; k < ri; k++) {
        var prevRow = parentRows[k]
        if (!prevRow) continue
        for (var ci = 0; ci < prevRow.cells.length; ci++) {
          var c = prevRow.cells[ci]
          var rs = c.rowspan || 1
          var cs = c.colEnd - c.colStart + 1
          if (k + rs > ri && c.colStart <= colIdx && colIdx < c.colStart + cs) {
            return true
          }
        }
      }
      return false
    },

    // ==================== 构建配置 ====================

    /** 计算哪些 leaf 列被 rowspan 覆盖（从父级行穿透到叶子行） */
    _getLeafColumns() {
      var self = this
      var totalParentRows = this.parentRows.length
      var totalHeaderRows = totalParentRows + 1
      var covered = new Set()

      this.parentRows.forEach(function(row, ri) {
        row.cells.forEach(function(cell) {
          var remainingRows = totalHeaderRows - ri
          if ((cell.rowspan || 1) >= remainingRows) {
            for (var c = cell.colStart; c <= cell.colEnd; c++) {
              covered.add(c)
            }
          }
        })
      })

      return this.columns.map(function(c) { return c.prop }).filter(function(prop, i) {
        return !covered.has(i)
      })
    },

    buildHeaders() {
      var self = this
      var totalParentRows = this.parentRows.length
      var totalHeaderRows = totalParentRows + 1
      var totalCols = this.columns.length
      var rows = []

      // 1. 父级行：必须覆盖所有列，空缺列自动补位
      this.parentRows.forEach(function(row, ri) {
        var headerRow = []
        var col = 0

        // 按 colStart 排序，方便顺序处理
        var sorted = row.cells.slice().sort(function(a, b) { return a.colStart - b.colStart })

        sorted.forEach(function(cell) {
          // 补空缺：如果分组单元格的 colStart > 当前 col，说明中间有空列
          while (col < cell.colStart) {
            // 空缺列 → 自动添加，rowspan 穿透到叶子行
            var rs = totalHeaderRows - ri
            var h = { label: self.columns[col].label, prop: self.columns[col].prop }
            if (rs > 1) h.rowspan = rs
            headerRow.push(h)
            col++
          }

          // 放置分组单元格
          var h = { label: cell.label || '' }
          var cs = Math.max(1, cell.colEnd - cell.colStart + 1)
          if (cs > 1) h.colspan = cs
          var rs = cell.rowspan || 1
          if (rs > 1) h.rowspan = rs

          // 单列分组 + rowspan 穿透到叶子行 → 携带 prop
          var remainingRows = totalHeaderRows - ri
          if (cs === 1 && rs >= remainingRows) {
            h.prop = self.columns[col].prop
          }

          // 单元格样式 → 传递给 buildHeaderGrid 的 cellStyleMap
          var cst = cell.style || {}
          var hs = {}
          var fd = {}
          if (cst.font) fd.name = cst.font
          if (cst.fontSize) fd.sz = cst.fontSize
          if (cst.bold) fd.bold = true
          if (Object.keys(fd).length > 0) hs.font = fd
          if (cst.align) hs.alignment = { horizontal: cst.align, vertical: 'center', wrapText: true }
          if (Object.keys(hs).length > 0) h.style = hs

          headerRow.push(h)
          col += cs
        })

        // 尾部空缺列补位
        while (col < totalCols) {
          var rs = totalHeaderRows - ri
          var h = { label: self.columns[col].label, prop: self.columns[col].prop }
          if (rs > 1) h.rowspan = rs
          headerRow.push(h)
          col++
        }

        rows.push(headerRow)
      })

      // 2. 叶子行：排除被 rowspan 覆盖的列
      var coveredCols = new Set()
      this.parentRows.forEach(function(row, ri) {
        var sorted = row.cells.slice().sort(function(a, b) { return a.colStart - b.colStart })
        var col = 0

        sorted.forEach(function(cell) {
          while (col < cell.colStart) {
            // 空缺列自动补位 → 也穿透到叶子行，标记为覆盖
            coveredCols.add(col)
            col++
          }
          var cs = cell.colEnd - cell.colStart + 1
          var rs = cell.rowspan || 1
          var remainingRows = totalHeaderRows - ri
          if (rs >= remainingRows) {
            for (var c = cell.colStart; c <= cell.colEnd; c++) {
              coveredCols.add(c)
            }
          }
          col += cs
        })
        // 尾部空缺列也覆盖
        while (col < totalCols) {
          coveredCols.add(col)
          col++
        }
      })

      var leafRow = []
      this.columns.forEach(function(col, i) {
        if (!coveredCols.has(i)) {
          leafRow.push({ label: col.label, prop: col.prop })
        }
      })
      rows.push(leafRow)

      return rows
    },

    buildColWidths() {
      return this.columns.map(function(c) { return c.width })
    },

    /** 获取预览单元格样式（表头预览 + 页面内预览的表头部分） */
    getPreviewCellStyle(cell) {
      var ri = cell._row
      var colIdx = cell._col
      var col = this.columns[colIdx]
      if (!col) return {}

      // 基础：列配置的样式
      var style = {
        textAlign: col.align || 'center',
        fontWeight: col.bold ? 'bold' : 'normal'
      }
      if (col.font) style.fontFamily = col.font
      if (col.fontSize) style.fontSize = col.fontSize + 'px'

      // 父级行单元格样式覆盖
      if (ri < this.parentRows.length) {
        for (var i = 0; i < this.parentRows[ri].cells.length; i++) {
          var pc = this.parentRows[ri].cells[i]
          if (colIdx >= pc.colStart && colIdx <= pc.colEnd) {
            var ps = pc.style || {}
            if (ps.align) style.textAlign = ps.align
            if (ps.font) style.fontFamily = ps.font
            if (ps.fontSize) style.fontSize = ps.fontSize + 'px'
            if (ps.bold) style.fontWeight = 'bold'
            break
          }
        }
      }

      return style
    },

    /** 获取数据行单元格样式（页面内预览的数据部分） */
    getDataCellStyle(col) {
      var style = {
        textAlign: col.align || 'center',
        fontWeight: col.bold ? 'bold' : 'normal'
      }
      if (col.font) style.fontFamily = col.font
      if (col.fontSize) style.fontSize = col.fontSize + 'px'
      return style
    },

    /** 构建表头行高数组：每行可单独配置，未配置则用全局 headerRowHeight */
    buildHeaderRowHeights() {
      var global = this.headerRowHeight
      var rows = []
      this.parentRows.forEach(function(row) {
        rows.push(row.rowHeight != null && row.rowHeight !== '' ? row.rowHeight : global)
      })
      rows.push(this.leafRowHeight != null && this.leafRowHeight !== '' ? this.leafRowHeight : global)
      if (rows.length === 1) return rows[0]
      return rows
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
      return this.columns.map(function(c) {
        var s = {}
        if (c.align !== this.dataAlign) s.alignment = { horizontal: c.align, vertical: 'center', wrapText: true }
        var fd = {}
        if (c.font !== this.dataFont) fd.name = c.font
        if (c.fontSize !== this.dataFontSize) fd.sz = c.fontSize
        if (c.bold) fd.bold = true
        if (Object.keys(fd).length > 0) s.font = fd
        // 金额类列 → 自动加数字格式（千分位 + 两位小数）
        var t = (c.label || '') + '|' + (c.prop || '')
        if (/工资|薪资|薪水|收入|金额|价格|单价|费用|成本|合计|总额|薪酬|津贴|补贴|税|利润|折扣|营业额|销售额|到账|应付|应收|余额|本金|利息|salary|price|money|cost|fee|income|amount|pay|fund|capital|budget|revenue|profit|tax|bonus|commission|base|rate|total/i.test(t)) {
          s.numFmt = '#,##0.00'
        }
        return s
      }.bind(this))
    },

    _border() {
      var b = { style: 'thin', color: { rgb: '000000' } }
      return { top: b, bottom: b, left: b, right: b }
    },

    // ==================== 模拟数据（5 条） ====================

    buildSampleData() {
      var rows = []
      for (var i = 0; i < 5; i++) {
        var row = {}
        this.columns.forEach(function(c) {
          row[c.prop] = this._mockVal(c.label, c.prop, i)
        }.bind(this))
        rows.push(row)
      }
      return rows
    },

    _mockVal(label, prop, row) {
      var r = row % 5
      var t = (label || '') + '|' + (prop || '')

      if (/工资|薪资|薪水|收入|金额|价格|单价|费用|成本|合计|总额|薪酬|津贴|补贴|税|利润|折扣|营业额|销售额|到账|应付|应收|余额|本金|利息|年薪|月薪|底薪|时薪|总价|小计|salary|price|money|cost|fee|income|amount|pay|fund|capital|budget|revenue|profit|tax|bonus|commission|base|rate|total/i.test(t)) {
        return [15800.50, 12500.00, 9875.30, 18200.00, 14350.80][r]
      }
      if (/比例|占比|百分比|率$|比率|完成率|合格率|增长率|利率|税率|利润率|折扣率/i.test(t)) {
        return [0.8567, 0.9234, 0.7812, 0.6543, 0.9100][r]
      }
      if (/date$|日期|时间|time|入职|毕业|开工|竣工|成立|创建|更新|截止|生效|到期/i.test(t)) {
        return ['2024-01-15', '2024-02-20', '2024-03-10', '2024-04-05', '2024-05-18'][r]
      }
      if (/name$|姓名|负责人|经理|主管|联系人|员工|教师|学生|用户名|leader|manager|owner|creator/i.test(t)) {
        return ['张三', '李四', '王五', '赵六', '钱七'][r]
      }
      if (/dept|部门|科室|组$|团队|机构|单位|班级|学院|分公司/i.test(t)) {
        return ['技术部', '产品部', '设计部', '市场部', '财务部'][r]
      }
      if (/age|年龄|岁/i.test(t)) {
        return [28, 32, 25, 35, 30][r]
      }
      if (/num|数量|count|序号|编号|工号|学号|人数|天数|月数|次数|件数|间数|台数|批号|订单号/i.test(t)) {
        return [100, 200, 150, 180, 120][r]
      }
      if (/phone|电话|tel|手机|联系方式|手机号/i.test(t)) {
        return ['13800001111', '13800002222', '13800003333', '13800004444', '13800005555'][r]
      }
      if (/email|邮箱|邮件/i.test(t)) {
        return ['zhangsan@company.com', 'lisi@company.com', 'wangwu@company.com', 'zhaoliu@company.com', 'qianqi@company.com'][r]
      }
      if (/address|地址|住址|位置/i.test(t)) {
        return ['北京市朝阳区', '上海市浦东新区', '广州市天河区', '深圳市南山区', '杭州市西湖区'][r]
      }
      if (/status|状态/i.test(t)) {
        return ['进行中', '已完成', '未开始', '已暂停', '已完成'][r]
      }
      if (/level|等级|级别|职级/i.test(t)) {
        return ['高级', '中级', '初级', '高级', '中级'][r]
      }
      if (/type|类型|分类|类别/i.test(t)) {
        return ['A类', 'B类', 'C类', 'A类', 'B类'][r]
      }
      if (/progress|进度/i.test(t)) {
        return ['75%', '100%', '45%', '60%', '90%'][r]
      }
      if (/remark|备注|desc|描述|说明|意见|评价|评语/i.test(t)) {
        return ['表现优秀，建议重点培养', '工作认真负责', '综合能力突出', '需加强沟通能力', '技术能力强'][r]
      }
      if (/gender|sex|性别/i.test(t)) {
        return ['男', '女', '男', '女', '男'][r]
      }
      if (/学历|education|学位/i.test(t)) {
        return ['本科', '硕士', '博士', '本科', '硕士'][r]
      }
      if (/project|项目|名称|title|标题|subject|主题/i.test(t)) {
        return ['前端优化项目', '数据迁移项目', '系统升级项目', '安全审计项目', '性能调优项目'][r]
      }
      return ['示例数据A', '示例数据B', '示例数据C', '示例数据D', '示例数据E'][r]
    },

    // ==================== 预览导出 ====================

    previewExport() {
      if (!this.validate()) return
      exportExcel({
        headers: this.buildHeaders(),
        data: this.buildSampleData(),
        sheetName: this.sheetName,
        fileName: this.fileName,
        colWidths: this.buildColWidths(),
        headerRowHeight: this.buildHeaderRowHeights(),
        dataRowHeight: this.dataRowHeight,
        headerStyle: this.buildHeaderStyle(),
        cellStyle: this.buildCellStyle(),
        colStyles: this.buildColStyles()
      })
      this.tip('已导出预览 Excel，请查看下载文件')
    },

    // ==================== 生成代码 ====================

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
      :header-row-height="${this._js(this.buildHeaderRowHeights())}"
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
        // import axios from 'axios'
        // const res = await axios.get('/api/xxx/list', { params: this.queryParams })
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

    // ==================== JS 序列化 ====================

    _js(val, depth) {
      depth = depth || 0
      if (val === null || val === undefined) return 'null'
      if (typeof val === 'boolean') return String(val)
      if (typeof val === 'number') return String(val)
      if (typeof val === 'string') return "'" + val.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "'"

      var pad = this._sp(depth)
      var ip = this._sp(depth + 1)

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

    // ==================== 校验 ====================

    validate() {
      var empty = this.columns.some(function(c) { return !c.label || !c.prop })
      if (empty) {
        this.tip('请填写所有列的中文名和属性名', 'error')
        return false
      }
      // 检查重复 prop
      var props = this.columns.map(function(c) { return c.prop })
      var dup = props.find(function(p, i) { return props.indexOf(p) !== i })
      if (dup) {
        this.tip('属性名"' + dup + '"重复，请修改为不同名称', 'error')
        return false
      }
      // 校验父级行分组
      var overlap = false
      this.parentRows.forEach(function(row, ri) {
        var cells = row.cells
        for (var i = 0; i < cells.length; i++) {
          if (!cells[i].label) overlap = true
          if (cells[i].colStart > cells[i].colEnd) overlap = true
          for (var j = i + 1; j < cells.length; j++) {
            if (cells[i].colStart <= cells[j].colEnd && cells[j].colStart <= cells[i].colEnd) {
              overlap = true
            }
          }
        }
      })
      if (overlap) {
        this.tip('请检查父级行配置：标题不能为空、起始列≤结束列、分组范围不能重叠', 'error')
        return false
      }
      return true
    },

    // ==================== 复制 ====================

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

    // ==================== 配置持久化 ====================

    _saveConfig() {
      try {
        var data = {
          columns: this.columns,
          parentRows: this.parentRows,
          fileName: this.fileName,
          sheetName: this.sheetName,
          headerRowHeight: this.headerRowHeight,
          dataRowHeight: this.dataRowHeight,
          headerFont: this.headerFont,
          headerFontSize: this.headerFontSize,
          headerAlign: this.headerAlign,
          headerBgColor: this.headerBgColor,
          dataFont: this.dataFont,
          dataFontSize: this.dataFontSize,
          dataAlign: this.dataAlign,
          leafRowHeight: this.leafRowHeight,
          activeCustomTemplateId: this.activeCustomTemplateId,
          currentTemplate: this.currentTemplate
        }
        localStorage.setItem('gen3_config', JSON.stringify(data))
      } catch (e) { /* ignore */ }
    },

    _loadConfig() {
      try {
        var raw = localStorage.getItem('gen3_config')
        if (!raw) return
        this._applyConfigData(JSON.parse(raw))
      } catch (e) { /* ignore */ }
    },

    resetConfig() {
      if (!confirm('确认重置所有配置？此操作不可撤销。')) return
      localStorage.removeItem('gen3_config')
      location.reload()
    },

    exportConfigJson() {
      var data = {
        columns: this.columns, parentRows: this.parentRows,
        fileName: this.fileName, sheetName: this.sheetName,
        headerRowHeight: this.headerRowHeight, dataRowHeight: this.dataRowHeight,
        headerFont: this.headerFont, headerFontSize: this.headerFontSize,
        headerAlign: this.headerAlign, headerBgColor: this.headerBgColor,
        dataFont: this.dataFont, dataFontSize: this.dataFontSize,
        dataAlign: this.dataAlign, leafRowHeight: this.leafRowHeight,
        activeCustomTemplateId: this.activeCustomTemplateId,
        currentTemplate: this.currentTemplate
      }
      var blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' })
      var a = document.createElement('a')
      a.href = URL.createObjectURL(blob)
      a.download = (this.fileName || 'config') + '.json'
      a.click()
      URL.revokeObjectURL(a.href)
      this.tip('配置已导出为 JSON 文件')
    },

    importConfigJson(e) {
      var file = e.target.files[0]
      if (!file) return
      var self = this
      var reader = new FileReader()
      reader.onload = function() {
        try {
          var data = JSON.parse(reader.result)
          self._pushUndo()
          self._applyConfigData(data)
          self.tip('配置已导入')
        } catch (err) {
          self.tip('导入失败：' + err.message, 'error')
        }
      }
      reader.readAsText(file)
      e.target.value = ''
    },

    _applyConfigData(data) {
      if (data.columns && data.columns.length) this.columns = data.columns
      if (data.parentRows) this.parentRows = data.parentRows
      if (data.fileName != null) this.fileName = data.fileName
      if (data.sheetName != null) this.sheetName = data.sheetName
      if (data.headerRowHeight != null) this.headerRowHeight = data.headerRowHeight
      if (data.dataRowHeight != null) this.dataRowHeight = data.dataRowHeight
      if (data.headerFont != null) this.headerFont = data.headerFont
      if (data.headerFontSize != null) this.headerFontSize = data.headerFontSize
      if (data.headerAlign != null) this.headerAlign = data.headerAlign
      if (data.headerBgColor != null) this.headerBgColor = data.headerBgColor
      if (data.dataFont != null) this.dataFont = data.dataFont
      if (data.dataFontSize != null) this.dataFontSize = data.dataFontSize
      if (data.dataAlign != null) this.dataAlign = data.dataAlign
      if (data.leafRowHeight !== undefined) this.leafRowHeight = data.leafRowHeight
      if (data.activeCustomTemplateId) this.activeCustomTemplateId = data.activeCustomTemplateId
      if (data.currentTemplate) this.currentTemplate = data.currentTemplate
    },

    // ==================== Toast ====================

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
  background: linear-gradient(135deg, #6a11cb, #2575fc);
  color: #fff; padding: 20px 24px; text-align: center;
}
.gen-header h1 { font-size: 26px; margin-bottom: 6px; }
.gen-header p  { font-size: 14px; opacity: .85; }

.gen-body { max-width: 1020px; margin: 0 auto; padding: 24px 16px; }

/* ---- Section Head Row ---- */
.section-head-row { display: flex; align-items: center; gap: 10px; margin-bottom: 14px; flex-wrap: wrap; }
.section-head-row h2 { margin-bottom: 0; padding-bottom: 0; border-bottom: none; }
.template-select { padding: 4px 8px; border: 1px solid #dcdfe6; border-radius: 4px; font-size: 13px; color: #606266; background: #fff; outline: none; max-width: 180px; }
.template-select:focus { border-color: #409eff; }
.btn-sm { padding: 4px 10px; font-size: 12px; }

/* ---- Template Panel ---- */
.tpl-panel {
  background: #f7f8fc; border: 1px solid #e4e7ed; border-radius: 8px;
  padding: 14px 16px; margin-bottom: 16px;
}
.tpl-actions { margin-bottom: 12px; }
.tpl-section { margin-bottom: 10px; }
.tpl-section-title { font-size: 12px; color: #909399; font-weight: 600; margin-bottom: 6px; text-transform: uppercase; letter-spacing: 1px; }
.tpl-row {
  display: flex; align-items: center; gap: 8px;
  padding: 6px 10px; background: #fff; border-radius: 4px; margin-bottom: 4px;
  border: 1px solid #ebeef5;
}
.tpl-name { flex: 1; font-size: 13px; color: #303133; }
.tpl-tag { font-size: 10px; padding: 1px 6px; border-radius: 3px; }
.tpl-builtin { background: #ecf5ff; color: #409eff; }
.tpl-custom { background: #f0f9eb; color: #67c23a; }
.tpl-btn {
  padding: 2px 8px; font-size: 11px; border: 1px solid #dcdfe6; border-radius: 3px;
  background: #fff; color: #606266; cursor: pointer;
}
.tpl-btn:hover { color: #409eff; border-color: #b3d8ff; }
.tpl-btn-warn:hover { color: #e6a23c; border-color: #f5dab1; }
.tpl-btn-danger:hover { color: #f56c6c; border-color: #fbc4c4; }
.tpl-empty { color: #c0c4cc; font-size: 12px; padding: 8px 0; }
.tpl-active { background: #ecf5ff !important; border-color: #409eff !important; }
.tpl-active .tpl-name { color: #409eff; font-weight: 600; }

.section {
  background: #fff; border-radius: 10px;
  box-shadow: 0 2px 10px rgba(0,0,0,.05);
  padding: 20px 24px; margin-bottom: 20px;
}
.section h2 {
  font-size: 16px; font-weight: 600; margin-bottom: 14px;
  padding-bottom: 10px; border-bottom: 1px solid #f0f0f0;
  display: flex; align-items: center; gap: 10px;
}
.hint { font-size: 12px; color: #999; font-weight: 400; }

/* ---- Column Table ---- */
.table-scroll { overflow-x: auto; }
.col-table {
  width: 100%; border-collapse: collapse;
  font-size: 13px; min-width: 740px;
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
td.center { text-align: center; }

/* 拖拽手柄 */
.grip { cursor: grab; color: #c0c4cc; font-size: 16px; user-select: none; }
.grip:active { cursor: grabbing; }
.col-table tr.dragging { opacity: 0.35; }
.col-table tr.drop-above td { border-top: 2px solid #409eff !important; }

.btn-x {
  background: none; border: none; color: #f56c6c;
  font-size: 16px; cursor: pointer; padding: 2px 6px; border-radius: 4px;
}
.btn-x:hover { background: #fef0f0; }
.btn-x:disabled { color: #ddd; cursor: not-allowed; }

.btn-add {
  margin-top: 10px; padding: 7px 18px; background: #f0f9eb; color: #67c23a;
  border: 1px dashed #b3e19d; border-radius: 4px; cursor: pointer; font-size: 13px;
}
.btn-add:hover { background: #e1f3d8; }

/* ---- Import Bar ---- */
.import-bar { display: flex; gap: 8px; margin-top: 10px; }
.btn-import {
  padding: 6px 14px; background: #ecf5ff; color: #409eff;
  border: 1px dashed #b3d8ff; border-radius: 4px; cursor: pointer; font-size: 12px;
}
.btn-import:hover { background: #d9ecff; }

/* ---- Row Height ---- */
.rh-row {
  display: flex; align-items: center; gap: 8px; margin-top: 10px;
}
.rh-label { font-size: 12px; color: #606266; white-space: nowrap; }
.rh-input {
  width: 64px; padding: 4px 8px; border: 1px solid #dcdfe6;
  border-radius: 4px; font-size: 12px; outline: none;
}
.rh-input:focus { border-color: #409eff; }
.rh-hint { font-size: 11px; color: #c0c4cc; }

/* ---- Parent Header Rows ---- */
.empty-hint {
  padding: 20px; text-align: center; color: #999; font-size: 13px;
  background: #fafafa; border-radius: 6px; margin-bottom: 12px;
}
.parent-row-card {
  background: #f7f8fc; border: 1px solid #e4e7ed; border-radius: 8px;
  padding: 14px 16px; margin-bottom: 12px;
}
.parent-row-head {
  display: flex; align-items: center; gap: 8px;
  margin-bottom: 10px;
}
.row-tag {
  font-size: 13px; font-weight: 600; color: #6a11cb;
  background: #f0ebff; padding: 3px 10px; border-radius: 4px;
}
.group-cell {
  display: flex; align-items: center; gap: 6px; margin-bottom: 8px;
}
.g-label { width: 140px; }
.g-sel { width: 140px; }
.g-arrow { color: #999; font-size: 12px; }
.g-rs-label { font-size: 12px; color: #909399; white-space: nowrap; }
.g-rs { width: 50px !important; }
.btn-add-sm {
  padding: 4px 14px; background: #ecf5ff; color: #409eff;
  border: 1px dashed #b3d8ff; border-radius: 4px; cursor: pointer; font-size: 12px;
}
.btn-add-sm:hover { background: #d9ecff; }
.btn-toggle-style {
  padding: 3px 12px; background: none; color: #909399;
  border: 1px dashed #dcdfe6; border-radius: 4px; cursor: pointer;
  font-size: 11px; margin: 4px 0;
}
.btn-toggle-style:hover { color: #409eff; border-color: #b3d8ff; }

/* ---- Group Cell Style ---- */
.group-cell-style {
  display: flex; align-items: center; gap: 6px; margin-bottom: 6px;
  padding: 4px 8px; background: #f0f2f5; border-radius: 4px;
}
.gs-tag { font-size: 11px; color: #909399; white-space: nowrap; }
.gs-inp {
  padding: 4px 6px; border: 1px solid #dcdfe6; border-radius: 3px;
  font-size: 12px; outline: none;
}
.gs-inp:focus { border-color: #409eff; }
.gs-w { width: 56px; }
.gs-sel { width: 72px; }
.gs-fs { width: 50px; }
.gs-ck { width: 14px; height: 14px; cursor: pointer; accent-color: #409eff; }

/* ---- Preview Table ---- */
.preview-wrap { margin-top: 16px; }
.preview-title {
  font-size: 13px; font-weight: 600; color: #606266;
  margin-bottom: 8px;
}
.preview-table {
  width: 100%; border-collapse: collapse; font-size: 13px;
  background: #fff; border: 1px solid #ebeef5;
}
.preview-table th {
  border: 1px solid #dcdfe6; padding: 10px 14px;
  background: #f0f5ff; color: #303133; text-align: center;
  font-weight: 500;
}
.cell-editable { cursor: pointer; transition: background .15s; }
.cell-editable:hover { background: #e0eaff; }
.cell-editing { padding: 0 !important; }
.inline-edit-input {
  width: 100%; height: 100%; border: none; outline: none;
  padding: 10px 14px; font-size: 13px; text-align: center;
  background: #fffbe6; box-sizing: border-box;
}

/* ---- Full Preview ---- */
.preview-scroll { overflow-x: auto; }
.full-preview-table td {
  border: 1px solid #dcdfe6; padding: 8px 12px;
  text-align: center; color: #606266; font-size: 13px;
}
.full-preview-table tr:nth-child(even) td { background: #fafafa; }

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
.btn-ghost { background: #fff; color: #409eff; border: 2px solid #409eff; }
.btn-ghost:hover { background: #ecf5ff; }
.btn-main {
  background: linear-gradient(135deg, #6a11cb, #2575fc);
  color: #fff; box-shadow: 0 3px 12px rgba(106,17,203,.3);
}
.btn-main:hover { transform: translateY(-1px); box-shadow: 0 5px 16px rgba(106,17,203,.4); }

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
.code-block .hl-kw { color: #569cd6; }
.code-block .hl-str { color: #ce9178; }
.code-block .hl-cmt { color: #6a9955; font-style: italic; }
.code-block .hl-tag { color: #4ec9b0; }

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
