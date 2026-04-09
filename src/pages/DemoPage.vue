<template>
  <div id="app">
    <!-- Toast -->
    <transition name="toast-fade">
      <div v-if="toast.visible" :class="['toast', toast.type]">{{ toast.message }}</div>
    </transition>

    <!-- Header -->
    <header class="page-header">
      <h1>ExcelExport 组件演示</h1>
      <p>行高 · 列宽 · 对齐 · 字体 · 字号 · 全部可配置</p>
    </header>

    <div class="page-content">

      <!-- ====== 示例一：员工薪资表（列级样式） ====== -->
      <section class="card">
        <div class="card-head">
          <h2>示例一：员工薪资表</h2>
          <div class="tags">
            <span class="tag blue">列级样式</span>
            <span class="tag green">不同对齐</span>
            <span class="tag orange">不同字体</span>
          </div>
        </div>
        <p class="card-desc">
          姓名/部门左对齐 · 金额右对齐+宋体14号 · 备注居中 · 表头行高35pt · 数据行高24pt
        </p>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th colspan="2">员工信息</th>
                <th colspan="3">薪资详情</th>
                <th rowspan="2">备注</th>
              </tr>
              <tr>
                <th>姓名</th>
                <th>部门</th>
                <th>基本工资</th>
                <th>绩效奖金</th>
                <th>实发工资</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(r, i) in salaryData" :key="i">
                <td>{{ r.name }}</td>
                <td>{{ r.department }}</td>
                <td class="num">{{ r.baseSalary.toLocaleString() }}</td>
                <td class="num">{{ r.bonus.toLocaleString() }}</td>
                <td class="num">{{ r.realSalary.toLocaleString() }}</td>
                <td>{{ r.remark }}</td>
              </tr>
            </tbody>
          </table>
        </div>
        <div class="card-foot">
          <ExcelExport
            :headers="salaryHeaders"
            :data="salaryData"
            file-name="员工薪资表"
            :col-widths="[10, 10, 14, 14, 14, 10]"
            :header-row-height="[36, 28]"
            :data-row-height="24"
            :header-style="salaryHeaderStyle"
            :cell-style="salaryCellStyle"
            :col-styles="salaryColStyles"
            @export-success="showToast('员工薪资表导出成功')"
            @export-error="handleError"
          >
            <button class="btn primary">导出员工薪资表</button>
          </ExcelExport>
        </div>
      </section>

      <!-- ====== 示例二：年度销售报表（自定义表头字体+颜色） ====== -->
      <section class="card">
        <div class="card-head">
          <h2>示例二：年度销售报表</h2>
          <div class="tags">
            <span class="tag blue">三级表头</span>
            <span class="tag purple">自定义颜色</span>
          </div>
        </div>
        <p class="card-desc">
          深蓝表头白色字体 · 金额列右对齐Arial12号 · 合计列加粗红字 · 行高40/30/28/22
        </p>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th colspan="7">2024年度销售数据汇总</th>
              </tr>
              <tr>
                <th colspan="2">区域信息</th>
                <th colspan="2">Q1销售</th>
                <th colspan="2">Q2销售</th>
                <th rowspan="2">合计</th>
              </tr>
              <tr>
                <th>区域</th>
                <th>负责人</th>
                <th>线上</th>
                <th>线下</th>
                <th>线上</th>
                <th>线下</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(r, i) in salesData" :key="i">
                <td>{{ r.region }}</td>
                <td>{{ r.manager }}</td>
                <td class="num">{{ r.q1Online.toLocaleString() }}</td>
                <td class="num">{{ r.q1Offline.toLocaleString() }}</td>
                <td class="num">{{ r.q2Online.toLocaleString() }}</td>
                <td class="num">{{ r.q2Offline.toLocaleString() }}</td>
                <td class="num bold">{{ r.total.toLocaleString() }}</td>
              </tr>
            </tbody>
          </table>
        </div>
        <div class="card-foot">
          <ExcelExport
            :headers="salesHeaders"
            :data="salesData"
            file-name="年度销售报表"
            :col-widths="[10, 10, 14, 14, 14, 14, 16]"
            :header-row-height="[40, 30, 28]"
            :data-row-height="22"
            :header-style="salesHeaderStyle"
            :cell-style="salesCellStyle"
            :col-styles="salesColStyles"
            @export-success="showToast('年度销售报表导出成功')"
            @export-error="handleError"
          >
            <button class="btn primary">导出年度销售报表</button>
          </ExcelExport>
        </div>
      </section>

      <!-- ====== 示例三：项目进度表（最简用法） ====== -->
      <section class="card">
        <div class="card-head">
          <h2>示例三：项目进度表</h2>
          <div class="tags">
            <span class="tag green">单行表头</span>
            <span class="tag gray">全局样式</span>
          </div>
        </div>
        <p class="card-desc">
          单行表头 · 全局宋体12号 · 居中对齐 · 表头行高32pt · 数据行高26pt
        </p>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>项目名称</th>
                <th>负责人</th>
                <th>状态</th>
                <th>进度</th>
                <th>开始日期</th>
                <th>截止日期</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(r, i) in projectData" :key="i">
                <td>{{ r.name }}</td>
                <td>{{ r.leader }}</td>
                <td><span :class="['status', r.statusClass]">{{ r.status }}</span></td>
                <td>
                  <div class="progress-bar">
                    <div class="progress-fill" :style="{ width: r.progress }"></div>
                    <span class="progress-text">{{ r.progress }}</span>
                  </div>
                </td>
                <td>{{ r.startDate }}</td>
                <td>{{ r.endDate }}</td>
              </tr>
            </tbody>
          </table>
        </div>
        <div class="card-foot">
          <ExcelExport
            :headers="projectHeaders"
            :data="projectData"
            file-name="项目进度表"
            :col-widths="[18, 10, 10, 10, 14, 14]"
            :header-row-height="32"
            :data-row-height="26"
            :header-style="projectHeaderStyle"
            :cell-style="projectCellStyle"
            @export-success="showToast('项目进度表导出成功')"
            @export-error="handleError"
          >
            <button class="btn primary">导出项目进度表</button>
          </ExcelExport>
        </div>
      </section>

    </div>

    <!-- Footer -->
    <footer class="page-footer">
      <p>ExcelExport · Vue2 + xlsx-js-style · 行高 · 列宽 · 字体 · 对齐 · 全可配</p>
    </footer>
  </div>
</template>

<script>
import ExcelExport from '@/components/ExcelExport/ExcelExport.vue'

export default {
  name: 'DemoPage',
  components: { ExcelExport },

  data() {
    return {
      toast: { visible: false, message: '', type: 'success' },
      toastTimer: null,

      // ===================== 示例一：员工薪资表 =====================
      salaryHeaders: [
        [
          { label: '员工信息', colspan: 2 },
          { label: '薪资详情', colspan: 3 },
          { label: '备注', prop: 'remark', rowspan: 2 }
        ],
        [
          { label: '姓名', prop: 'name' },
          { label: '部门', prop: 'department' },
          { label: '基本工资', prop: 'baseSalary' },
          { label: '绩效奖金', prop: 'bonus' },
          { label: '实发工资', prop: 'realSalary' }
        ]
      ],
      salaryData: [
        { name: '张伟', department: '技术部', baseSalary: 15000, bonus: 5000, realSalary: 20000, remark: '优秀' },
        { name: '李娜', department: '产品部', baseSalary: 12000, bonus: 3000, realSalary: 15000, remark: '良好' },
        { name: '王强', department: '设计部', baseSalary: 11000, bonus: 2500, realSalary: 13500, remark: '良好' },
        { name: '赵敏', department: '技术部', baseSalary: 14000, bonus: 4500, realSalary: 18500, remark: '优秀' },
        { name: '孙磊', department: '市场部', baseSalary: 10000, bonus: 4000, realSalary: 14000, remark: '合格' },
        { name: '周婷', department: '人事部', baseSalary: 9000, bonus: 2000, realSalary: 11000, remark: '合格' },
        { name: '吴昊', department: '技术部', baseSalary: 16000, bonus: 5500, realSalary: 21500, remark: '优秀' },
        { name: '郑雪', department: '财务部', baseSalary: 13000, bonus: 3000, realSalary: 16000, remark: '良好' }
      ],
      // 表头全局样式：微软雅黑 12号 加粗 蓝色背景
      salaryHeaderStyle: {
        font: { name: '微软雅黑', bold: true, sz: 12 },
        fill: { patternType: 'solid', fgColor: { rgb: 'D9E1F2' } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true }
      },
      // 数据区全局样式：微软雅黑 11号
      salaryCellStyle: {
        font: { name: '微软雅黑', sz: 11 },
        alignment: { vertical: 'center', wrapText: true }
      },
      // 每列样式覆盖（同时作用于表头和数据区）
      salaryColStyles: [
        // 列0 姓名：左对齐
        { alignment: { horizontal: 'left' } },
        // 列1 部门：左对齐
        { alignment: { horizontal: 'left' } },
        // 列2 基本工资：右对齐 + 宋体 14号
        { font: { name: '宋体', sz: 14 }, alignment: { horizontal: 'right' } },
        // 列3 绩效奖金：右对齐 + 宋体 14号
        { font: { name: '宋体', sz: 14 }, alignment: { horizontal: 'right' } },
        // 列4 实发工资：右对齐 + 宋体 14号 加粗
        { font: { name: '宋体', sz: 14, bold: true }, alignment: { horizontal: 'right' } },
        // 列5 备注：居中
        { alignment: { horizontal: 'center' } }
      ],

      // ===================== 示例二：年度销售报表 =====================
      salesHeaders: [
        [
          { label: '2024年度销售数据汇总', colspan: 7,
            style: { font: { name: '微软雅黑', bold: true, sz: 16, color: { rgb: 'FFFFFF' } } }
          }
        ],
        [
          { label: '区域信息', colspan: 2 },
          { label: 'Q1销售', colspan: 2 },
          { label: 'Q2销售', colspan: 2 },
          { label: '合计', prop: 'total', rowspan: 2 }
        ],
        [
          { label: '区域', prop: 'region' },
          { label: '负责人', prop: 'manager' },
          { label: '线上', prop: 'q1Online' },
          { label: '线下', prop: 'q1Offline' },
          { label: '线上', prop: 'q2Online' },
          { label: '线下', prop: 'q2Offline' }
        ]
      ],
      salesData: [
        { region: '华东', manager: '陈明', q1Online: 580000, q1Offline: 320000, q2Online: 620000, q2Offline: 350000, total: 1870000 },
        { region: '华南', manager: '黄丽', q1Online: 450000, q1Offline: 280000, q2Online: 510000, q2Offline: 310000, total: 1550000 },
        { region: '华北', manager: '刘洋', q1Online: 520000, q1Offline: 380000, q2Online: 480000, q2Offline: 420000, total: 1800000 },
        { region: '华中', manager: '王芳', q1Online: 380000, q1Offline: 220000, q2Online: 420000, q2Offline: 260000, total: 1280000 },
        { region: '西南', manager: '张磊', q1Online: 310000, q1Offline: 180000, q2Online: 350000, q2Offline: 210000, total: 1050000 },
        { region: '东北', manager: '赵静', q1Online: 260000, q1Offline: 150000, q2Online: 290000, q2Offline: 170000, total: 870000 }
      ],
      // 深蓝背景 白色字体
      salesHeaderStyle: {
        font: { name: '微软雅黑', bold: true, sz: 11, color: { rgb: 'FFFFFF' } },
        fill: { patternType: 'solid', fgColor: { rgb: '2F5496' } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true }
      },
      salesCellStyle: {
        font: { name: 'Arial', sz: 11 },
        alignment: { vertical: 'center' }
      },
      // 金额列右对齐，合计列加粗红色
      salesColStyles: [
        { alignment: { horizontal: 'center' } },
        { alignment: { horizontal: 'center' } },
        { alignment: { horizontal: 'right' } },
        { alignment: { horizontal: 'right' } },
        { alignment: { horizontal: 'right' } },
        { alignment: { horizontal: 'right' } },
        { font: { name: 'Arial', sz: 12, bold: true, color: { rgb: 'CC0000' } }, alignment: { horizontal: 'right' } }
      ],

      // ===================== 示例三：项目进度表 =====================
      projectHeaders: [
        [
          { label: '项目名称', prop: 'name' },
          { label: '负责人', prop: 'leader' },
          { label: '状态', prop: 'status' },
          { label: '进度', prop: 'progress' },
          { label: '开始日期', prop: 'startDate' },
          { label: '截止日期', prop: 'endDate' }
        ]
      ],
      projectData: [
        { name: '官网改版', leader: '张伟', status: '进行中', progress: '75%', statusClass: 's-doing', startDate: '2024-01-15', endDate: '2024-06-30' },
        { name: '移动端APP', leader: '李娜', status: '已完成', progress: '100%', statusClass: 's-done', startDate: '2023-10-01', endDate: '2024-03-15' },
        { name: '数据大屏', leader: '王强', status: '进行中', progress: '45%', statusClass: 's-doing', startDate: '2024-03-01', endDate: '2024-08-31' },
        { name: '内部管理系统', leader: '赵敏', status: '未开始', progress: '0%', statusClass: 's-todo', startDate: '2024-07-01', endDate: '2024-12-31' },
        { name: '客户CRM', leader: '孙磊', status: '进行中', progress: '60%', statusClass: 's-doing', startDate: '2024-02-15', endDate: '2024-07-31' },
        { name: 'AI智能客服', leader: '吴昊', status: '测试中', progress: '90%', statusClass: 's-test', startDate: '2024-01-01', endDate: '2024-04-30' }
      ],
      projectHeaderStyle: {
        font: { name: '宋体', bold: true, sz: 12 },
        fill: { patternType: 'solid', fgColor: { rgb: 'E2EFDA' } },
        alignment: { horizontal: 'center', vertical: 'center' }
      },
      projectCellStyle: {
        font: { name: '宋体', sz: 12 },
        alignment: { horizontal: 'center', vertical: 'center' }
      }
    }
  },

  methods: {
    showToast(message, type = 'success') {
      if (this.toastTimer) clearTimeout(this.toastTimer)
      this.toast = { visible: true, message, type }
      this.toastTimer = setTimeout(() => { this.toast.visible = false }, 3000)
    },
    handleError(err) {
      this.showToast('导出失败：' + err.message, 'error')
    }
  }
}
</script>

<style scoped>
.page-header {
  background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
  color: #fff;
  padding: 20px 24px;
  text-align: center;
}
.page-header h1 { font-size: 28px; font-weight: 600; margin-bottom: 8px; }
.page-header p  { font-size: 15px; opacity: 0.85; }

.page-content { max-width: 1100px; margin: 0 auto; padding: 32px 16px; }

.card {
  background: #fff;
  border-radius: 10px;
  box-shadow: 0 2px 12px rgba(0,0,0,.06);
  margin-bottom: 28px;
  overflow: hidden;
}
.card-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 20px 24px;
  border-bottom: 1px solid #f0f0f0;
}
.card-head h2 { font-size: 18px; font-weight: 600; }

.tags { display: flex; gap: 8px; }
.tag { padding: 3px 10px; border-radius: 4px; font-size: 12px; font-weight: 500; }
.tag.blue   { background: #ecf5ff; color: #409eff; }
.tag.green  { background: #f0f9eb; color: #67c23a; }
.tag.orange { background: #fdf6ec; color: #e6a23c; }
.tag.purple { background: #f3f0ff; color: #7c5cfc; }
.tag.gray   { background: #f4f4f5; color: #909399; }

.card-desc { padding: 12px 24px 0; color: #888; font-size: 14px; }

.table-wrap { padding: 16px 24px; overflow-x: auto; }
table { width: 100%; border-collapse: collapse; font-size: 14px; }
th, td { border: 1px solid #ebeef5; padding: 10px 14px; text-align: center; }
th { background: #fafafa; font-weight: 600; color: #303133; }
tbody tr:nth-child(even) { background: #fafcff; }
td.num { font-variant-numeric: tabular-nums; text-align: right; }
td.bold { font-weight: 600; }

.status { display: inline-block; padding: 2px 10px; border-radius: 10px; font-size: 12px; }
.s-done  { background: #e1f3d8; color: #529b2e; }
.s-doing { background: #d9ecff; color: #337ecc; }
.s-test  { background: #fde2e2; color: #c45656; }
.s-todo  { background: #e9e9eb; color: #737673; }

.progress-bar {
  position: relative;
  width: 100%;
  height: 22px;
  background: #ebeef5;
  border-radius: 11px;
  overflow: hidden;
}
.progress-fill {
  height: 100%;
  background: linear-gradient(90deg, #409eff, #67c23a);
  border-radius: 11px;
  transition: width 0.3s;
}
.progress-text {
  position: absolute;
  top: 50%;
  left: 50%;
  transform: translate(-50%, -50%);
  font-size: 12px;
  font-weight: 600;
  color: #303133;
}

.card-foot {
  padding: 16px 24px;
  display: flex;
  justify-content: flex-end;
  border-top: 1px solid #f0f0f0;
}

.btn {
  padding: 10px 28px;
  border: none;
  border-radius: 6px;
  cursor: pointer;
  font-size: 14px;
  font-weight: 500;
  transition: all 0.25s;
}
.btn.primary {
  background: linear-gradient(135deg, #409eff, #667eea);
  color: #fff;
  box-shadow: 0 3px 10px rgba(64,158,255,.35);
}
.btn.primary:hover {
  transform: translateY(-1px);
  box-shadow: 0 5px 15px rgba(64,158,255,.45);
}
.btn.primary:active { transform: translateY(0); }

.toast {
  position: fixed;
  top: 24px;
  right: 24px;
  padding: 14px 28px;
  border-radius: 8px;
  color: #fff;
  font-size: 14px;
  font-weight: 500;
  z-index: 9999;
  box-shadow: 0 4px 16px rgba(0,0,0,.15);
}
.toast.success { background: #67c23a; }
.toast.error   { background: #f56c6c; }
.toast-fade-enter-active,
.toast-fade-leave-active { transition: all 0.35s ease; }
.toast-fade-enter,
.toast-fade-leave-to { transform: translateX(120px); opacity: 0; }

.page-footer { text-align: center; padding: 32px 0; color: #aaa; font-size: 13px; }
</style>
