import XLSX from 'xlsx-js-style'

// ======================== 工具函数 ========================

/**
 * 深度合并样式对象（后者覆盖前者）
 */
function deepMerge(target, source) {
  if (!source) return target
  const result = { ...target }
  for (const key of Object.keys(source)) {
    if (source[key] && typeof source[key] === 'object' && !Array.isArray(source[key])) {
      result[key] = deepMerge(result[key] || {}, source[key])
    } else if (source[key] !== undefined && source[key] !== null) {
      result[key] = source[key]
    }
  }
  return result
}

// ======================== 默认样式 ========================

export const DEFAULT_HEADER_STYLE = {
  font: { name: '微软雅黑', bold: true, sz: 11 },
  fill: { patternType: 'solid', fgColor: { rgb: 'D9E1F2' } },
  alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
  border: {
    top: { style: 'thin', color: { rgb: '000000' } },
    bottom: { style: 'thin', color: { rgb: '000000' } },
    left: { style: 'thin', color: { rgb: '000000' } },
    right: { style: 'thin', color: { rgb: '000000' } }
  }
}

export const DEFAULT_CELL_STYLE = {
  font: { name: '微软雅黑', sz: 10 },
  alignment: { vertical: 'center', wrapText: true },
  border: {
    top: { style: 'thin', color: { rgb: '000000' } },
    bottom: { style: 'thin', color: { rgb: '000000' } },
    left: { style: 'thin', color: { rgb: '000000' } },
    right: { style: 'thin', color: { rgb: '000000' } }
  }
}

// ======================== 表头构建 ========================

/**
 * 从 headerConfig 自动构建表头网格
 * 自动从 colspan/rowspan 推导合并规则
 *
 * @param {Array<Array<Object>>} headerConfig
 *   每个单元格支持: { label, prop, colspan, rowspan, style }
 * @returns {{ aoa, merges, colProps, totalCols, cellStyleMap }}
 */
export function buildHeaderGrid(headerConfig) {
  const totalHeaderRows = headerConfig.length
  const occupied = new Set()
  const cellMap = {}          // 'r-c' -> { label, prop, style }
  const merges = []

  for (let r = 0; r < totalHeaderRows; r++) {
    let colIdx = 0
    for (const cell of headerConfig[r]) {
      while (occupied.has(`${r}-${colIdx}`)) {
        colIdx++
      }
      const cs = cell.colspan || 1
      const rs = cell.rowspan || 1

      cellMap[`${r}-${colIdx}`] = {
        label: cell.label || '',
        prop: cell.prop || '',
        style: cell.style || null
      }

      for (let dr = 0; dr < rs; dr++) {
        for (let dc = 0; dc < cs; dc++) {
          if (dr === 0 && dc === 0) continue
          occupied.add(`${r + dr}-${colIdx + dc}`)
        }
      }

      if (cs > 1 || rs > 1) {
        merges.push({
          s: { r, c: colIdx },
          e: { r: r + rs - 1, c: colIdx + cs - 1 }
        })
      }

      colIdx += cs
    }
  }

  let totalCols = 0
  for (const key of [...Object.keys(cellMap), ...occupied]) {
    const c = parseInt(key.split('-')[1], 10)
    if (c + 1 > totalCols) totalCols = c + 1
  }

  const aoa = []
  for (let r = 0; r < totalHeaderRows; r++) {
    const row = []
    for (let c = 0; c < totalCols; c++) {
      const key = `${r}-${c}`
      row.push(cellMap[key] ? cellMap[key].label : '')
    }
    aoa.push(row)
  }

  const colProps = []
  for (let c = 0; c < totalCols; c++) {
    let prop = null
    for (let r = totalHeaderRows - 1; r >= 0; r--) {
      const key = `${r}-${c}`
      if (cellMap[key] && cellMap[key].prop) {
        prop = cellMap[key].prop
        break
      }
    }
    colProps.push(prop)
  }

  // 提取每个表头单元格的独立样式
  const cellStyleMap = {}
  for (const key of Object.keys(cellMap)) {
    if (cellMap[key].style) {
      cellStyleMap[key] = cellMap[key].style
    }
  }

  return { aoa, merges, colProps, totalCols, cellStyleMap }
}

// ======================== 数据构建 ========================

/**
 * 将 JSON 对象数组映射为二维数组
 */
export function buildDataRows(data, colProps) {
  if (!Array.isArray(data)) return []
  return data.map(item => {
    return colProps.map(prop => {
      if (prop === null || prop === '') return ''
      const val = item[prop]
      return val !== undefined && val !== null ? val : ''
    })
  })
}

// ======================== 样式应用 ========================

/**
 * 为工作表单元格添加样式（支持多层合并）
 *
 * 样式优先级（从低到高）：
 *   1. 内置默认样式 (DEFAULT_HEADER_STYLE / DEFAULT_CELL_STYLE)
 *   2. 全局覆盖       (headerStyle / cellStyle)
 *   3. 列级覆盖       (colStyles[c]) —— 同时作用于表头和数据区
 *   4. 单元格覆盖     (headerCellStyles['r-c']) —— 仅表头，来自 headerConfig 的 style 字段
 */
function applyCellStyle(ws, headerRows, options) {
  if (!ws['!ref']) return
  const range = XLSX.utils.decode_range(ws['!ref'])

  const hStyle = options.headerStyle || DEFAULT_HEADER_STYLE
  const cStyle = options.cellStyle || DEFAULT_CELL_STYLE
  const colStyles = options.colStyles || []
  const headerCellStyles = options.headerCellStyles || {}

  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c })
      if (!ws[addr]) {
        ws[addr] = { v: '', t: 's' }
      }

      let finalStyle
      if (r < headerRows) {
        // 表头区：默认 -> 全局headerStyle -> 列级 -> 单元格级
        finalStyle = deepMerge({}, DEFAULT_HEADER_STYLE)
        finalStyle = deepMerge(finalStyle, hStyle)
        if (colStyles[c]) finalStyle = deepMerge(finalStyle, colStyles[c])
        const cellKey = `${r}-${c}`
        if (headerCellStyles[cellKey]) finalStyle = deepMerge(finalStyle, headerCellStyles[cellKey])
      } else {
        // 数据区：默认 -> 全局cellStyle -> 列级
        finalStyle = deepMerge({}, DEFAULT_CELL_STYLE)
        finalStyle = deepMerge(finalStyle, cStyle)
        if (colStyles[c]) finalStyle = deepMerge(finalStyle, colStyles[c])
      }

      ws[addr].s = finalStyle
    }
  }
}

/**
 * 设置行高
 * @param {Object} ws - worksheet
 * @param {number} headerRows - 表头行数
 * @param {number|Array} headerRowHeight - 表头行高（pt），数字或数组
 * @param {number|Array} dataRowHeight - 数据行高（pt），数字或数组
 * @param {number} totalDataRows - 数据行总数
 */
function applyRowHeight(ws, headerRows, headerRowHeight, dataRowHeight, totalDataRows) {
  const rows = []

  for (let r = 0; r < headerRows; r++) {
    const h = Array.isArray(headerRowHeight) ? (headerRowHeight[r] || 25) : (headerRowHeight || 25)
    rows.push({ hpt: h })
  }
  for (let r = 0; r < totalDataRows; r++) {
    const h = Array.isArray(dataRowHeight) ? (dataRowHeight[r] || 18) : (dataRowHeight || 18)
    rows.push({ hpt: h })
  }

  ws['!rows'] = rows
}

// ======================== 导出主函数 ========================

/**
 * 导出 Excel
 * @param {Object} options
 * @param {Array}  options.headers         - 表头配置
 * @param {Array}  options.data            - JSON 数据
 * @param {string} options.sheetName       - 工作表名
 * @param {string} options.fileName        - 文件名
 * @param {Array}  options.colWidths       - 列宽（字符数）
 * @param {Object} options.headerStyle     - 表头全局样式
 * @param {Object} options.cellStyle       - 数据区全局样式
 * @param {Array}  options.colStyles       - 每列样式覆盖
 * @param {number|Array} options.headerRowHeight - 表头行高(pt)
 * @param {number|Array} options.dataRowHeight   - 数据行高(pt)
 * @param {Array}  options.dataMerges      - 数据区合并规则
 */
export function exportExcel(options) {
  const {
    headers,
    data = [],
    sheetName = 'Sheet1',
    fileName = 'export',
    colWidths,
    headerStyle,
    cellStyle,
    colStyles,
    headerRowHeight,
    dataRowHeight,
    dataMerges = []
  } = options

  // 1. 构建表头
  const { aoa, merges, colProps, totalCols, cellStyleMap } = buildHeaderGrid(headers)
  const headerRowCount = aoa.length

  // 2. 构建数据行
  const dataRows = buildDataRows(data, colProps)

  // 3. 合并
  const allData = [...aoa, ...dataRows]

  // 4. 创建工作表
  const ws = XLSX.utils.aoa_to_sheet(allData)

  // 5. 合并规则
  const allMerges = [...merges]
  if (dataMerges.length > 0) {
    dataMerges.forEach(m => {
      allMerges.push({
        s: { r: m.s.r + headerRowCount, c: m.s.c },
        e: { r: m.e.r + headerRowCount, c: m.e.c }
      })
    })
  }
  ws['!merges'] = allMerges

  // 6. 列宽
  if (colWidths && colWidths.length > 0) {
    ws['!cols'] = colWidths.map(w => typeof w === 'object' ? w : { wch: w })
  } else {
    ws['!cols'] = Array(totalCols).fill({ wch: 14 })
  }

  // 7. 行高
  applyRowHeight(ws, headerRowCount, headerRowHeight, dataRowHeight, dataRows.length)

  // 8. 样式（多层合并）
  applyCellStyle(ws, headerRowCount, {
    headerStyle,
    cellStyle,
    colStyles,
    headerCellStyles: cellStyleMap
  })

  // 9. 导出
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, sheetName)
  XLSX.writeFile(wb, `${fileName}.xlsx`)
}
