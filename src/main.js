import './style.css'
import * as XLSX from 'xlsx'
import * as echarts from 'echarts'

const STORE_KEY = 'dashboard.studio.multi.v2'

const sampleSources = [
  {
    name: '销售明细',
    rows: [
      { 日期: '2026-01-05', 月份: '1月', 地区: '华东', 销售员: '张三', 品类: '服饰', 销售额: 12800, 订单数: 128, 利润: 3200 },
      { 日期: '2026-01-12', 月份: '1月', 地区: '华南', 销售员: '王五', 品类: '数码', 销售额: 22600, 订单数: 96, 利润: 5600 },
      { 日期: '2026-01-20', 月份: '1月', 地区: '华北', 销售员: '赵六', 品类: '家居', 销售额: 16800, 订单数: 141, 利润: 4100 },
      { 日期: '2026-01-28', 月份: '1月', 地区: '西南', 销售员: '钱七', 品类: '食品', 销售额: 9400, 订单数: 72, 利润: 1800 },
      { 日期: '2026-02-03', 月份: '2月', 地区: '华东', 销售员: '张三', 品类: '数码', 销售额: 31400, 订单数: 138, 利润: 7900 },
      { 日期: '2026-02-11', 月份: '2月', 地区: '华东', 销售员: '李四', 品类: '家居', 销售额: 18900, 订单数: 124, 利润: 4700 },
      { 日期: '2026-02-18', 月份: '2月', 地区: '华南', 销售员: '王五', 品类: '服饰', 销售额: 15200, 订单数: 110, 利润: 3600 },
      { 日期: '2026-02-25', 月份: '2月', 地区: '华北', 销售员: '赵六', 品类: '数码', 销售额: 27800, 订单数: 119, 利润: 6600 },
      { 日期: '2026-02-28', 月份: '2月', 地区: '西南', 销售员: '钱七', 品类: '服饰', 销售额: 16400, 订单数: 88, 利润: 3900 },
      { 日期: '2026-03-05', 月份: '3月', 地区: '华东', 销售员: '张三', 品类: '食品', 销售额: 14300, 订单数: 96, 利润: 3100 },
      { 日期: '2026-03-12', 月份: '3月', 地区: '华东', 销售员: '李四', 品类: '数码', 销售额: 29500, 订单数: 131, 利润: 7200 },
      { 日期: '2026-03-18', 月份: '3月', 地区: '华南', 销售员: '王五', 品类: '家居', 销售额: 17600, 订单数: 102, 利润: 4300 },
      { 日期: '2026-03-22', 月份: '3月', 地区: '华北', 销售员: '赵六', 品类: '食品', 销售额: 11200, 订单数: 84, 利润: 2400 },
      { 日期: '2026-03-28', 月份: '3月', 地区: '西南', 销售员: '钱七', 品类: '数码', 销售额: 24100, 订单数: 127, 利润: 5800 },
      { 日期: '2026-04-08', 月份: '4月', 地区: '华东', 销售员: '张三', 品类: '家居', 销售额: 20800, 订单数: 115, 利润: 5200 },
      { 日期: '2026-04-16', 月份: '4月', 地区: '华南', 销售员: '王五', 品类: '食品', 销售额: 13500, 订单数: 91, 利润: 2900 },
      { 日期: '2026-04-22', 月份: '4月', 地区: '华北', 销售员: '赵六', 品类: '数码', 销售额: 33200, 订单数: 145, 利润: 8400 },
      { 日期: '2026-04-28', 月份: '4月', 地区: '西南', 销售员: '钱七', 品类: '服饰', 销售额: 18700, 订单数: 108, 利润: 4500 },
    ],
  },
  {
    name: '回款记录',
    rows: [
      { 月份: '1月', 地区: '华东', 负责人: '张三', 回款金额: 9800, 回款状态: '已回款' },
      { 月份: '1月', 地区: '华南', 负责人: '王五', 回款金额: 18000, 回款状态: '已回款' },
      { 月份: '1月', 地区: '华北', 负责人: '赵六', 回款金额: 12000, 回款状态: '部分回款' },
      { 月份: '1月', 地区: '西南', 负责人: '钱七', 回款金额: 7500, 回款状态: '已回款' },
      { 月份: '2月', 地区: '华东', 负责人: '张三', 回款金额: 26000, 回款状态: '已回款' },
      { 月份: '2月', 地区: '华东', 负责人: '李四', 回款金额: 15000, 回款状态: '部分回款' },
      { 月份: '2月', 地区: '华南', 负责人: '王五', 回款金额: 12000, 回款状态: '逾期' },
      { 月份: '2月', 地区: '华北', 负责人: '赵六', 回款金额: 22000, 回款状态: '已回款' },
      { 月份: '2月', 地区: '西南', 负责人: '钱七', 回款金额: 13000, 回款状态: '已回款' },
      { 月份: '3月', 地区: '华东', 负责人: '张三', 回款金额: 11500, 回款状态: '逾期' },
      { 月份: '3月', 地区: '华东', 负责人: '李四', 回款金额: 17000, 回款状态: '已回款' },
      { 月份: '3月', 地区: '华南', 负责人: '王五', 回款金额: 14000, 回款状态: '已回款' },
      { 月份: '3月', 地区: '华北', 负责人: '赵六', 回款金额: 21000, 回款状态: '部分回款' },
      { 月份: '3月', 地区: '西南', 负责人: '钱七', 回款金额: 19500, 回款状态: '已回款' },
      { 月份: '4月', 地区: '华东', 负责人: '张三', 回款金额: 16800, 回款状态: '已回款' },
      { 月份: '4月', 地区: '华南', 负责人: '王五', 回款金额: 13500, 回款状态: '已回款' },
      { 月份: '4月', 地区: '华北', 负责人: '赵六', 回款金额: 26500, 回款状态: '已回款' },
      { 月份: '4月', 地区: '西南', 负责人: '钱七', 回款金额: 14200, 回款状态: '逾期' },
    ],
  },
  {
    name: '库存数据',
    rows: [
      { 仓库: '上海仓', 地区: '华东', 品类: '服饰', 库存: 3800, 成本: 76000 },
      { 仓库: '上海仓', 地区: '华东', 品类: '数码', 库存: 920, 成本: 184000 },
      { 仓库: '上海仓', 地区: '华东', 品类: '食品', 库存: 1200, 成本: 24000 },
      { 仓库: '广州仓', 地区: '华南', 品类: '数码', 库存: 1560, 成本: 109200 },
      { 仓库: '广州仓', 地区: '华南', 品类: '食品', 库存: 6200, 成本: 49600 },
      { 仓库: '广州仓', 地区: '华南', 品类: '服饰', 库存: 2800, 成本: 56000 },
      { 仓库: '北京仓', 地区: '华北', 品类: '家居', 库存: 2100, 成本: 84000 },
      { 仓库: '北京仓', 地区: '华北', 品类: '数码', 库存: 780, 成本: 156000 },
      { 仓库: '北京仓', 地区: '华北', 品类: '食品', 库存: 3400, 成本: 27200 },
      { 仓库: '成都仓', 地区: '西南', 品类: '服饰', 库存: 3200, 成本: 64000 },
      { 仓库: '成都仓', 地区: '西南', 品类: '食品', 库存: 4800, 成本: 38400 },
      { 仓库: '成都仓', 地区: '西南', 品类: '数码', 库存: 1100, 成本: 88000 },
    ],
  },
  {
    name: '售后工单',
    rows: [
      { 月份: '1月', 地区: '华东', 客服: '李四', 工单数: 45, 处理时长: 18 },
      { 月份: '1月', 地区: '华南', 客服: '王五', 工单数: 62, 处理时长: 25 },
      { 月份: '1月', 地区: '华北', 客服: '赵六', 工单数: 38, 处理时长: 15 },
      { 月份: '1月', 地区: '西南', 客服: '钱七', 工单数: 29, 处理时长: 12 },
      { 月份: '2月', 地区: '华东', 客服: '李四', 工单数: 51, 处理时长: 22 },
      { 月份: '2月', 地区: '华东', 客服: '张三', 工单数: 28, 处理时长: 14 },
      { 月份: '2月', 地区: '华南', 客服: '王五', 工单数: 58, 处理时长: 28 },
      { 月份: '2月', 地区: '华北', 客服: '赵六', 工单数: 42, 处理时长: 16 },
      { 月份: '2月', 地区: '西南', 客服: '钱七', 工单数: 35, 处理时长: 14 },
      { 月份: '3月', 地区: '华东', 客服: '李四', 工单数: 67, 处理时长: 30 },
      { 月份: '3月', 地区: '华南', 客服: '王五', 工单数: 71, 处理时长: 32 },
      { 月份: '3月', 地区: '华北', 客服: '赵六', 工单数: 48, 处理时长: 19 },
      { 月份: '3月', 地区: '西南', 客服: '钱七', 工单数: 33, 处理时长: 13 },
      { 月份: '4月', 地区: '华东', 客服: '李四', 工单数: 55, 处理时长: 24 },
      { 月份: '4月', 地区: '华东', 客服: '张三', 工单数: 31, 处理时长: 15 },
      { 月份: '4月', 地区: '华南', 客服: '王五', 工单数: 64, 处理时长: 26 },
      { 月份: '4月', 地区: '华北', 客服: '赵六', 工单数: 52, 处理时长: 21 },
      { 月份: '4月', 地区: '西南', 客服: '钱七', 工单数: 40, 处理时长: 17 },
    ],
  },
  {
    name: '采购记录',
    rows: [
      { 月份: '1月', 地区: '华东', 采购员: '张三', 采购额: 45000, 供应商数: 8 },
      { 月份: '1月', 地区: '华南', 采购员: '王五', 采购额: 62000, 供应商数: 12 },
      { 月份: '1月', 地区: '华北', 采购员: '赵六', 采购额: 38000, 供应商数: 6 },
      { 月份: '1月', 地区: '西南', 采购员: '钱七', 采购额: 41000, 供应商数: 7 },
      { 月份: '2月', 地区: '华东', 采购员: '张三', 采购额: 58000, 供应商数: 10 },
      { 月份: '2月', 地区: '华东', 采购员: '李四', 采购额: 33000, 供应商数: 5 },
      { 月份: '2月', 地区: '华南', 采购员: '王五', 采购额: 67000, 供应商数: 14 },
      { 月份: '2月', 地区: '华北', 采购员: '赵六', 采购额: 52000, 供应商数: 9 },
      { 月份: '2月', 地区: '西南', 采购员: '钱七', 采购额: 46000, 供应商数: 8 },
      { 月份: '3月', 地区: '华东', 采购员: '张三', 采购额: 49000, 供应商数: 8 },
      { 月份: '3月', 地区: '华东', 采购员: '李四', 采购额: 38000, 供应商数: 6 },
      { 月份: '3月', 地区: '华南', 采购员: '王五', 采购额: 71000, 供应商数: 15 },
      { 月份: '3月', 地区: '华北', 采购员: '赵六', 采购额: 55000, 供应商数: 10 },
      { 月份: '3月', 地区: '西南', 采购员: '钱七', 采购额: 56000, 供应商数: 11 },
      { 月份: '4月', 地区: '华东', 采购员: '张三', 采购额: 43000, 供应商数: 7 },
      { 月份: '4月', 地区: '华南', 采购员: '王五', 采购额: 69000, 供应商数: 13 },
      { 月份: '4月', 地区: '华北', 采购员: '赵六', 采购额: 64000, 供应商数: 13 },
      { 月份: '4月', 地区: '西南', 采购员: '钱七', 采购额: 52000, 供应商数: 9 },
    ],
  },
]

const chartTypes = [
  { type: 'kpi', name: '指标卡' },
  { type: 'bar', name: '柱状图' },
  { type: 'line', name: '折线图' },
  { type: 'pie', name: '饼图' },
  { type: 'combo', name: '组合图' },
  { type: 'table', name: '数据表' },
  { type: 'pivot', name: '透视表' },
]

const aggregations = [
  ['sum', '求和'],
  ['avg', '平均'],
  ['count', '计数'],
  ['max', '最大'],
  ['min', '最小'],
]

let state = normalizeState(loadState()) || createInitialState()
const mountedCharts = new Map()
let relationModalOpen = false
let openSlicerId = null
let dimensionModalData = null

function uid() {
  if (window.crypto?.randomUUID) return window.crypto.randomUUID()
  return `id-${Date.now()}-${Math.random().toString(16).slice(2)}`
}

function createInitialState() {
  const sources = sampleSources.map(source => createDataSource(source.rows, source.name))
  const [sales, payment, inventory, tickets, purchase] = sources
  const dimensions = [
    {
      id: 'dim-person',
      name: '人员',
      links: {
        [sales.id]: '销售员',
        [payment.id]: '负责人',
        [tickets.id]: '客服',
        [purchase.id]: '采购员',
      },
    },
    {
      id: 'dim-region',
      name: '地区',
      links: {
        [sales.id]: '地区',
        [payment.id]: '地区',
        [inventory.id]: '地区',
        [tickets.id]: '地区',
        [purchase.id]: '地区',
      },
    },
    {
      id: 'dim-month',
      name: '月份',
      links: {
        [sales.id]: '月份',
        [payment.id]: '月份',
        [tickets.id]: '月份',
        [purchase.id]: '月份',
      },
    },
  ]
  return {
    dataSources: sources,
    activeSourceId: sources[0].id,
    selectedId: 'chart-1',
    dimensions,
    filters: {},
    widgets: [
      createWidget({ id: 'chart-1', dataSourceId: sales.id, type: 'kpi', title: '总销售额', x: '地区', y: '销售额', aggregation: 'sum', width: 3, height: 260 }, sales),
      createWidget({ id: 'chart-2', dataSourceId: payment.id, type: 'kpi', title: '总回款金额', x: '地区', y: '回款金额', aggregation: 'sum', width: 3, height: 260 }, payment),
      createWidget({ id: 'chart-3', dataSourceId: tickets.id, type: 'kpi', title: '工单总数', x: '地区', y: '工单数', aggregation: 'sum', width: 3, height: 260 }, tickets),
      createWidget({ id: 'chart-4', dataSourceId: purchase.id, type: 'kpi', title: '总采购额', x: '地区', y: '采购额', aggregation: 'sum', width: 3, height: 260 }, purchase),
      createWidget({ id: 'chart-5', dataSourceId: sales.id, type: 'bar', title: '各地区销售额', x: '地区', y: '销售额', aggregation: 'sum', sortBy: 'y', sortDir: 'desc', width: 6, height: 340 }, sales),
      createWidget({ id: 'chart-6', dataSourceId: sales.id, type: 'line', title: '月度销售趋势', x: '月份', y: '销售额', aggregation: 'sum', sortBy: 'x', sortDir: 'asc', width: 6, height: 340 }, sales),
      createWidget({ id: 'chart-7', dataSourceId: sales.id, type: 'pie', title: '品类销售占比', x: '品类', y: '销售额', aggregation: 'sum', width: 4, height: 340 }, sales),
      createWidget({ id: 'chart-8', dataSourceId: payment.id, type: 'bar', title: '各负责人回款金额', x: '负责人', y: '回款金额', aggregation: 'sum', sortBy: 'y', sortDir: 'desc', width: 4, height: 340 }, payment),
      createWidget({ id: 'chart-9', dataSourceId: tickets.id, type: 'bar', title: '各客服工单数', x: '客服', y: '工单数', aggregation: 'sum', sortBy: 'y', sortDir: 'desc', width: 4, height: 340 }, tickets),
      createWidget({ id: 'chart-10', dataSourceId: purchase.id, type: 'line', title: '月度采购额趋势', x: '月份', y: '采购额', aggregation: 'sum', sortBy: 'x', sortDir: 'asc', width: 6, height: 340 }, purchase),
      createWidget({ id: 'chart-11', dataSourceId: inventory.id, type: 'table', title: '库存明细（仅受地区筛选）', x: '仓库', y: '库存', aggregation: 'sum', width: 6, height: 340 }, inventory),
      createWidget({ id: 'chart-12', dataSourceId: sales.id, type: 'combo', title: '销售额与利润', x: '月份', y: '销售额', y2: '利润', aggregation: 'sum', aggregation2: 'sum', sortBy: 'x', sortDir: 'asc', width: 6, height: 360 }, sales),
    ],
  }
}

function loadState() {
  try {
    const raw = localStorage.getItem(STORE_KEY)
    return raw ? JSON.parse(raw) : null
  } catch {
    return null
  }
}

function normalizeState(saved) {
  if (!saved) return null
  if (Array.isArray(saved.dataSources) && Array.isArray(saved.widgets)) {
    return {
      ...saved,
      dataSources: saved.dataSources.map(source => ({
        ...source,
        fieldOrder: source.fieldOrder || source.fields?.map(field => field.name) || [],
      })),
      widgets: saved.widgets.map(widget => ({ width: 6, height: 360, sortBy: 'x', sortDir: 'asc', visibleFields: [], pivotColumn: widget.x, ...widget })),
      dimensions: Array.isArray(saved.dimensions) ? saved.dimensions.map(d => ({ id: d.id || uid(), name: d.name || '未命名', links: d.links && typeof d.links === 'object' ? d.links : {} })) : [],
      filters: saved.filters && typeof saved.filters === 'object' ? saved.filters : {},
    }
  }
  if (saved.dataset?.rows) {
    const source = createDataSource(saved.dataset.rows, saved.dataset.name || saved.dataset.fileName || '数据源1')
    return {
      dataSources: [source],
      activeSourceId: source.id,
      selectedId: saved.selectedId || saved.widgets?.[0]?.id || null,
      widgets: (saved.widgets || []).map(widget => ({ ...widget, dataSourceId: source.id })),
    }
  }
  return null
}

function saveState() {
  localStorage.setItem(STORE_KEY, JSON.stringify(state))
}

function escapeHTML(value) {
  return String(value ?? '').replace(/[&<>'"]/g, char => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    "'": '&#39;',
    '"': '&quot;',
  }[char]))
}

function parseNumber(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null
  const text = String(value ?? '').trim().replace(/,/g, '').replace(/[￥¥$%]/g, '')
  if (!/^[-+]?\d+(\.\d+)?$/.test(text)) return null
  return Number(text)
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value
  const text = String(value ?? '').trim()
  if (!text || /^\d+(\.\d+)?$/.test(text)) return null
  const match = text.match(/^(\d{4})[-/.年](\d{1,2})(?:[-/.月](\d{1,2}))?/) || text.match(/^(\d{4})(\d{2})(\d{2})$/)
  if (!match) return null
  const date = new Date(Number(match[1]), Number(match[2] || 1) - 1, Number(match[3] || 1))
  return Number.isNaN(date.getTime()) ? null : date
}

function inferType(values) {
  const sample = values.filter(value => String(value ?? '').trim() !== '').slice(0, 100)
  if (!sample.length) return 'empty'
  const nums = sample.filter(value => parseNumber(value) !== null).length / sample.length
  const dates = sample.filter(value => parseDate(value) !== null).length / sample.length
  if (dates >= 0.75) return 'date'
  if (nums >= 0.85) return 'number'
  return 'text'
}

function createDataSource(rows, name) {
  const cleanedRows = rows.filter(row => Object.values(row).some(value => String(value ?? '').trim() !== ''))
  const headers = Object.keys(cleanedRows[0] || {})
  const fields = headers.map(field => ({ name: field, type: inferType(cleanedRows.map(row => row[field])) }))
  return { id: uid(), name, rows: cleanedRows, fields, fieldOrder: fields.map(field => field.name), updatedAt: new Date().toISOString() }
}

function orderedFields(source) {
  const order = source.fieldOrder || []
  return [...source.fields].sort((a, b) => {
    const ai = order.indexOf(a.name)
    const bi = order.indexOf(b.name)
    if (ai === -1 && bi === -1) return 0
    if (ai === -1) return 1
    if (bi === -1) return -1
    return ai - bi
  })
}

function fieldIcon(type) {
  if (type === 'number') return '123'
  if (type === 'date') return '日'
  if (type === 'empty') return '-'
  return '文'
}

function moveField(sourceId, fieldName, direction) {
  const source = sourceById(sourceId)
  const order = [...(source.fieldOrder || source.fields.map(field => field.name))]
  const index = order.indexOf(fieldName)
  const nextIndex = index + direction
  if (index < 0 || nextIndex < 0 || nextIndex >= order.length) return
  const next = order[index]
  order[index] = order[nextIndex]
  order[nextIndex] = next
  source.fieldOrder = order
  saveState()
  render()
}

async function readFile(file) {
  const ext = file.name.split('.').pop().toLowerCase()
  if (ext === 'et') throw new Error('请将 WPS .et 另存为 .xlsx 后导入')
  const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true })
  const sheet = workbook.Sheets[workbook.SheetNames[0]]
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false })
  if (!rows.length) throw new Error('没有读取到数据')
  return rows
}

function sourceById(id) {
  return state.dataSources.find(source => source.id === id) || state.dataSources[0]
}

function activeSource() {
  return sourceById(state.activeSourceId)
}

function sourceField(source, name) {
  return source?.fields.find(field => field.name === name)
}

function filteredRows(source) {
  const dims = state.dimensions || []
  if (!dims.length || !source) return source?.rows || []
  const active = dims.filter(dim => {
    const field = dim.links?.[source.id]
    if (!field) return false
    const selected = state.filters?.[dim.id] || []
    return selected.length > 0
  })
  if (!active.length) return source.rows
  return source.rows.filter(row => active.every(dim => {
    const selected = state.filters[dim.id]
    return selected.includes(String(row[dim.links[source.id]] ?? '空值'))
  }))
}

function sourceHasActiveFilter(source) {
  return (state.dimensions || []).some(dim => {
    const field = dim.links?.[source.id]
    return field && (state.filters?.[dim.id] || []).length > 0
  })
}

function slicerCandidates(dim) {
  const set = new Set()
  for (const source of state.dataSources) {
    const field = dim.links?.[source.id]
    if (!field) continue
    for (const row of source.rows) set.add(String(row[field] ?? '空值'))
  }
  return [...set].sort((a, b) => a.localeCompare(b, 'zh-CN', { numeric: true }))
}

function totalActiveFilterCount() {
  return (state.dimensions || []).reduce((sum, dim) => sum + ((state.filters?.[dim.id] || []).length ? 1 : 0), 0)
}

function createWidget(overrides = {}, source = activeSource()) {
  const fields = source?.fields || []
  const textField = fields.find(field => field.type === 'text')?.name || fields[0]?.name || ''
  const numberField = fields.find(field => field.type === 'number')?.name || fields[1]?.name || textField
  return {
    id: uid(),
    dataSourceId: source?.id,
    type: 'bar',
    title: '新图表',
    x: textField,
    pivotColumn: fields.find(field => field.type === 'text' && field.name !== textField)?.name || textField,
    y: numberField,
    y2: fields.filter(field => field.type === 'number')[1]?.name || numberField,
    aggregation: 'sum',
    aggregation2: 'avg',
    timeGroup: sourceField(source, textField)?.type === 'date' ? 'month' : 'auto',
    sortBy: 'x',
    sortDir: 'asc',
    visibleFields: fields.map(field => field.name),
    limit: 20,
    width: 6,
    height: 360,
    ...overrides,
  }
}

function groupValue(row, widget, source) {
  const value = row[widget.x]
  if (sourceField(source, widget.x)?.type !== 'date') return String(value || '空值')
  const date = parseDate(value)
  if (!date) return String(value || '空值')
  const year = date.getFullYear()
  const month = String(date.getMonth() + 1).padStart(2, '0')
  const day = String(date.getDate()).padStart(2, '0')
  const group = widget.timeGroup === 'auto' ? 'month' : widget.timeGroup
  if (group === 'year') return String(year)
  if (group === 'quarter') return `${year} Q${Math.floor(date.getMonth() / 3) + 1}`
  if (group === 'month') return `${year}-${month}`
  if (group === 'day') return `${year}-${month}-${day}`
  return String(value || '空值')
}

function validateWidget(widget) {
  const source = sourceById(widget.dataSourceId)
  if (!source) return '数据源不存在'
  const names = source.fields.map(field => field.name)
  const missing = [widget.x, widget.y, widget.type === 'combo' ? widget.y2 : null, widget.type === 'pivot' ? widget.pivotColumn : null].filter(Boolean).filter(name => !names.includes(name))
  return missing.length ? `缺少字段：${missing.join('、')}` : ''
}

function aggregate(widget, metric = widget.y, aggregation = widget.aggregation) {
  const source = sourceById(widget.dataSourceId)
  const groups = new Map()
  for (const row of filteredRows(source)) {
    const key = widget.type === 'kpi' ? '总计' : groupValue(row, widget, source)
    const item = groups.get(key) || { name: key, values: [], count: 0 }
    item.count += 1
    item.values.push(aggregation === 'count' ? 1 : parseNumber(row[metric]) ?? 0)
    groups.set(key, item)
  }
  const result = [...groups.values()].map(item => {
    const values = item.values
    let value = values.reduce((sum, current) => sum + current, 0)
    if (aggregation === 'count') value = item.count
    if (aggregation === 'avg') value = value / Math.max(values.length, 1)
    if (aggregation === 'max') value = Math.max(...values)
    if (aggregation === 'min') value = Math.min(...values)
    return { name: item.name, value }
  })
  result.sort((a, b) => {
    const direction = widget.sortDir === 'desc' ? -1 : 1
    if (widget.sortBy === 'y') return (a.value - b.value) * direction
    return a.name.localeCompare(b.name, 'zh-CN', { numeric: true }) * direction
  })
  return result.slice(0, Number(widget.limit || 20))
}

function sortedTableRows(source, widget) {
  const rows = [...filteredRows(source)]
  rows.sort((a, b) => {
    const direction = widget.sortDir === 'desc' ? -1 : 1
    if (widget.sortBy === 'y') {
      const av = parseNumber(a[widget.y]) ?? 0
      const bv = parseNumber(b[widget.y]) ?? 0
      return (av - bv) * direction
    }
    return String(a[widget.x] ?? '').localeCompare(String(b[widget.x] ?? ''), 'zh-CN', { numeric: true }) * direction
  })
  return rows.slice(0, Number(widget.limit || 20))
}

function chartOption(widget) {
  const data = aggregate(widget)
  const names = data.map(item => item.name)
  const values = data.map(item => item.value)
  const rotate = names.length > 6 ? 35 : 0
  const valueLabel = {
    show: true,
    formatter: params => Number(params.value).toLocaleString('zh-CN', { maximumFractionDigits: 2 }),
    color: '#334155',
    fontSize: 11,
  }
  const categoryAxis = {
    type: 'category',
    data: names,
    axisLabel: { rotate, interval: 0, formatter: value => String(value).length > 10 ? `${String(value).slice(0, 10)}...` : value },
  }
  const base = {
    animationDuration: 450,
    color: ['#4f46e5', '#06b6d4', '#f97316', '#22c55e', '#ec4899'],
    grid: { left: 56, right: 32, top: 42, bottom: rotate ? 86 : 56, containLabel: true },
    tooltip: { trigger: widget.type === 'pie' ? 'item' : 'axis' },
  }
  if (widget.type === 'bar') return { ...base, xAxis: categoryAxis, yAxis: { type: 'value' }, series: [{ type: 'bar', data: values, barMaxWidth: 42, label: { ...valueLabel, position: 'top' } }] }
  if (widget.type === 'line') return { ...base, xAxis: { ...categoryAxis, boundaryGap: false }, yAxis: { type: 'value' }, series: [{ type: 'line', data: values, smooth: true, areaStyle: { opacity: 0.08 }, label: { ...valueLabel, position: 'top' } }] }
  if (widget.type === 'pie') return { ...base, legend: { bottom: 0, type: 'scroll' }, series: [{ type: 'pie', radius: ['42%', '68%'], center: ['50%', '43%'], data, label: { show: true, formatter: '{b}: {c}', color: '#334155' } }] }
  if (widget.type === 'combo') {
    const data2 = aggregate(widget, widget.y2, widget.aggregation2)
    return { ...base, legend: { top: 0 }, xAxis: categoryAxis, yAxis: [{ type: 'value' }, { type: 'value' }], series: [{ name: widget.y, type: 'bar', data: values, barMaxWidth: 36, label: { ...valueLabel, position: 'top' } }, { name: widget.y2, type: 'line', yAxisIndex: 1, smooth: true, data: data2.map(item => item.value), label: { ...valueLabel, position: 'top' } }] }
  }
  return {}
}

function renderFilterBar() {
  const dims = state.dimensions || []
  if (!dims.length) return ''
  const activeCount = totalActiveFilterCount()
  return `
    <div class="filter-bar" id="filterBar">
      <span class="filter-bar-title">筛选</span>
      <div class="filter-bar-list">
        ${dims.map(dim => {
          const candidates = slicerCandidates(dim)
          const selected = state.filters?.[dim.id] || []
          const linkedSources = state.dataSources.filter(s => dim.links?.[s.id]).length
          const summary = selected.length ? `已选 ${selected.length}` : '全部'
          return `
            <div class="slicer ${openSlicerId === dim.id ? 'open' : ''} ${selected.length ? 'active' : ''}">
              <button type="button" class="slicer-trigger" data-slicer-trigger="${dim.id}">
                <span class="slicer-name">${escapeHTML(dim.name)}</span>
                <span class="slicer-summary">${escapeHTML(summary)}</span>
                <span class="slicer-caret">▾</span>
              </button>
              ${openSlicerId === dim.id ? `
                <div class="slicer-popover">
                  <div class="slicer-popover-head">
                    <span>${escapeHTML(dim.name)} · 关联 ${linkedSources} 张表</span>
                    <div>
                      <button type="button" data-slicer-all="${dim.id}">全选</button>
                      <button type="button" data-slicer-clear="${dim.id}">清空</button>
                    </div>
                  </div>
                  <div class="slicer-popover-list">
                    ${candidates.length ? candidates.map(v => `
                      <label class="slicer-option">
                        <input type="checkbox" value="${escapeHTML(v)}" ${selected.includes(v) ? 'checked' : ''}>
                        <span>${escapeHTML(v)}</span>
                      </label>
                    `).join('') : '<div class="slicer-empty">该维度还没有任何表关联字段，请先在左侧「维度」中编辑。</div>'}
                  </div>
                </div>
              ` : ''}
            </div>
          `
        }).join('')}
      </div>
      ${activeCount ? `<button type="button" class="filter-reset" data-filter-reset>清除全部筛选（${activeCount}）</button>` : ''}
    </div>
  `
}

function renderDimensions() {
  const dims = state.dimensions || []
  return `
    <div class="dimensions">
      ${dims.map(dim => {
        const linkedCount = Object.values(dim.links || {}).filter(Boolean).length
        const linkedNames = state.dataSources.filter(s => dim.links?.[s.id]).map(s => s.name)
        return `
          <div class="dimension-row" data-dimension="${dim.id}">
            <div class="dimension-info">
              <b>${escapeHTML(dim.name)}</b>
              <span>${linkedCount ? `关联 ${linkedCount} 张表：${escapeHTML(linkedNames.join('、'))}` : '尚未关联任何表'}</span>
            </div>
            <div class="dimension-actions">
              <button data-edit-dimension="${dim.id}">编辑</button>
              <button data-delete-dimension="${dim.id}" class="danger">删除</button>
            </div>
          </div>
        `
      }).join('')}
      <button class="add-dimension" data-new-dimension>+ 新增维度</button>
      ${!dims.length ? '<p class="muted dim-hint">维度用于跨表统一筛选，比如建一个「人员」维度并给每张表绑定对应字段，就能在顶部一起筛选。</p>' : ''}
    </div>
  `
}

function renderDimensionModal() {
  if (!dimensionModalData) return ''
  const m = dimensionModalData
  const isEdit = state.dimensions.some(d => d.id === m.id)
  return `
    <div class="modal-backdrop" id="dimensionBackdrop">
      <div class="relation-modal dimension-modal">
        <div class="modal-head">
          <div><h2>${isEdit ? '编辑维度' : '新增维度'}</h2><p>给每张表绑定一个字段，取值相同的行会被视为同一组。不需要参与该维度的表选择「不参与」即可。</p></div>
          <button id="closeDimensionModal">关闭</button>
        </div>
        <form id="dimensionForm" class="dimension-form">
          <label class="dimension-name-label">维度名称<input name="name" value="${escapeHTML(m.name)}" placeholder="如 人员、月份、地区" required></label>
          <div class="dimension-links">
            <div class="dimension-links-head">为每张数据表选择对应字段</div>
            ${state.dataSources.map(source => {
              const fields = orderedFields(source)
              const current = m.links[source.id] || ''
              return `
                <label class="dimension-link-row">
                  <span class="dimension-link-source">${escapeHTML(source.name)}</span>
                  <select name="link_${source.id}">
                    <option value="">不参与</option>
                    ${fields.map(f => `<option value="${escapeHTML(f.name)}" ${current === f.name ? 'selected' : ''}>${escapeHTML(f.name)}（${f.type}）</option>`).join('')}
                  </select>
                </label>
              `
            }).join('')}
          </div>
          <div class="modal-actions">
            <button class="secondary" type="button" id="cancelDimension">取消</button>
            <button class="primary" type="submit">${isEdit ? '保存修改' : '创建维度'}</button>
          </div>
        </form>
      </div>
    </div>
  `
}

function render() {
  mountedCharts.forEach(chart => chart.dispose())
  mountedCharts.clear()
  const selected = state.widgets.find(widget => widget.id === state.selectedId)
  document.getElementById('app').innerHTML = `
    <header class="topbar">
      <div class="brand"><b>Dashboard Studio</b><span>${state.dataSources.length} 个数据源 · ${state.widgets.length} 个组件${totalActiveFilterCount() ? ' · 已启用筛选' : ''}</span></div>
      <div class="actions"><label>新增数据源<input id="addSourceInput" type="file" accept=".xlsx,.xls,.csv,.et"></label><button id="relationBtn">创建关联数据源</button><button id="resetBtn">重置示例</button></div>
    </header>
    ${renderFilterBar()}
    <main class="studio">
      <aside class="left-panel">
        <section><h3>数据源</h3>${renderSources()}</section>
        <section><h3>维度 <em class="section-hint">跨表筛选</em></h3>${renderDimensions()}</section>
        <section><h3>组件</h3><div class="visual-list">${chartTypes.map(item => `<button data-add="${item.type}">${item.name}</button>`).join('')}</div></section>
        <section><h3>当前字段</h3>${renderFields(activeSource())}</section>
      </aside>
      <section class="canvas"><div class="canvas-head"><h1>我的仪表盘模板</h1><span>每个图绑定一个数据源</span></div>${renderCanvas()}</section>
      <aside class="right-panel">${selected ? renderInspector(selected) : '<h3>属性</h3><p class="muted">选择画布组件，或从左侧添加一个组件。</p>'}</aside>
    </main>
    ${relationModalOpen ? renderRelationModal() : ''}
    ${renderDimensionModal()}
  `
  bindEvents()
  requestAnimationFrame(mountCharts)
}

function renderRelationModal() {
  const sources = state.dataSources
  const left = sources[0]
  const right = sources[1] || sources[0]
  const sourceOptions = selectedId => sources.map(source => `<option value="${source.id}" ${source.id === selectedId ? 'selected' : ''}>${escapeHTML(source.name)}</option>`).join('')
  const fieldOptions = source => orderedFields(source).map(field => `<option value="${escapeHTML(field.name)}">${escapeHTML(field.name)} (${field.type})</option>`).join('')
  return `
    <div class="modal-backdrop">
      <div class="relation-modal">
        <div class="modal-head">
          <div><h2>创建关联数据源</h2><p>选择两张表和关联字段，系统会生成一个新的合并数据源。</p></div>
          <button id="closeRelationModal">关闭</button>
        </div>
        <form id="relationForm" class="relation-form">
          <label>新数据源名称<input name="name" value="${escapeHTML(left.name)}_关联_${escapeHTML(right.name)}"></label>
          <label>主表<select name="leftSourceId" id="leftSourceSelect">${sourceOptions(left.id)}</select></label>
          <label>主表关联字段<select name="leftKey" id="leftKeySelect">${fieldOptions(left)}</select></label>
          <label>关联表<select name="rightSourceId" id="rightSourceSelect">${sourceOptions(right.id)}</select></label>
          <label>关联表关联字段<select name="rightKey" id="rightKeySelect">${fieldOptions(right)}</select></label>
          <div class="relation-note">关联方式：以主表为准进行左连接。主表所有行都会保留，关联表字段会补充到主表后面。</div>
          <div class="modal-actions"><button class="secondary" type="button" id="cancelRelation">取消</button><button class="primary" type="submit">创建关联数据源</button></div>
        </form>
      </div>
    </div>
  `
}

function renderSources() {
  return `<div class="sources">${state.dataSources.map(source => {
    const total = source.rows.length
    const shown = filteredRows(source).length
    const countText = sourceHasActiveFilter(source) ? `${shown}/${total} 行` : `${total} 行`
    return `
    <div class="source ${source.id === state.activeSourceId ? 'active' : ''}" data-source="${source.id}">
      <div><b>${escapeHTML(source.name)}</b><span>${countText} · ${source.fields.length} 字段</span></div>
      <div class="source-actions"><label>更新<input data-replace-source="${source.id}" type="file" accept=".xlsx,.xls,.csv,.et"></label><button data-delete-source="${source.id}">删除</button></div>
    </div>
  `
  }).join('')}</div>`
}

function renderFields(source) {
  return `<div class="fields">${orderedFields(source).map(field => `<div class="field-row"><i>${fieldIcon(field.type)}</i><span title="${escapeHTML(field.name)}">${escapeHTML(field.name)}</span><em>${field.type}</em></div>`).join('')}</div>`
}

function renderCanvas() {
  if (!state.widgets.length) return '<div class="blank"><h2>从左侧添加图表</h2><p>先选择一个数据源，再添加图表。</p></div>'
  return `<div class="grid">${state.widgets.map(widget => `<article class="widget ${widget.id === state.selectedId ? 'active' : ''}" style="grid-column: span ${widget.width || 6}; height:${widget.height || 360}px" data-select="${widget.id}"><div class="widget-head"><div><h3>${escapeHTML(widget.title)}</h3><span>${chartTypes.find(item => item.type === widget.type)?.name} · ${escapeHTML(sourceById(widget.dataSourceId)?.name || '')}</span></div><button data-delete="${widget.id}">删除</button></div>${renderWidgetBody(widget)}</article>`).join('')}</div>`
}

function renderWidgetBody(widget) {
  const error = validateWidget(widget)
  if (error) return `<div class="blank small">${escapeHTML(error)}</div>`
  const source = sourceById(widget.dataSourceId)
  if (widget.type === 'kpi') {
    const value = aggregate(widget)[0]?.value || 0
    return `<div class="kpi"><b>${value.toLocaleString('zh-CN', { maximumFractionDigits: 2 })}</b><span>${escapeHTML(widget.y)}</span></div>`
  }
  if (widget.type === 'table') {
    const orderedNames = orderedFields(source).map(field => field.name)
    const selectedFields = (widget.visibleFields?.length ? widget.visibleFields : orderedNames).filter(name => orderedNames.includes(name))
    const headers = selectedFields.length ? selectedFields : orderedNames
    const rows = sortedTableRows(source, widget)
    return `<div class="table"><table><thead><tr>${headers.map(header => `<th>${escapeHTML(header)}</th>`).join('')}</tr></thead><tbody>${rows.map(row => `<tr>${headers.map(header => `<td>${escapeHTML(row[header])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`
  }
  if (widget.type === 'pivot') return renderPivot(widget, source)
  return `<div class="chart" data-chart="${widget.id}"></div>`
}

function pivotAggregate(values, aggregation) {
  if (aggregation === 'count') return values.length
  if (!values.length) return 0
  if (aggregation === 'avg') return values.reduce((sum, value) => sum + value, 0) / values.length
  if (aggregation === 'max') return Math.max(...values)
  if (aggregation === 'min') return Math.min(...values)
  return values.reduce((sum, value) => sum + value, 0)
}

function renderPivot(widget, source) {
  const data = filteredRows(source)
  const rowField = widget.x
  const colField = widget.pivotColumn
  const valueField = widget.y
  const rows = [...new Set(data.map(row => String(row[rowField] || '空值')))]
  const cols = [...new Set(data.map(row => String(row[colField] || '空值')))]
  const limitedRows = rows.slice(0, Number(widget.limit || 50))
  const body = limitedRows.map(rowName => {
    const cells = cols.map(colName => {
      const values = data
        .filter(row => String(row[rowField] || '空值') === rowName && String(row[colField] || '空值') === colName)
        .map(row => widget.aggregation === 'count' ? 1 : parseNumber(row[valueField]) ?? 0)
      return pivotAggregate(values, widget.aggregation)
    })
    const total = pivotAggregate(cells, 'sum')
    return `<tr><th>${escapeHTML(rowName)}</th>${cells.map(value => `<td>${value.toLocaleString('zh-CN', { maximumFractionDigits: 2 })}</td>`).join('')}<td>${total.toLocaleString('zh-CN', { maximumFractionDigits: 2 })}</td></tr>`
  }).join('')
  const colTotals = cols.map(colName => {
    const values = data
      .filter(row => cols.includes(String(row[colField] || '空值')) && String(row[colField] || '空值') === colName)
      .map(row => widget.aggregation === 'count' ? 1 : parseNumber(row[valueField]) ?? 0)
    return pivotAggregate(values, widget.aggregation)
  })
  const grandTotal = pivotAggregate(colTotals, 'sum')
  return `<div class="table pivot"><table><thead><tr><th>${escapeHTML(rowField)} \\ ${escapeHTML(colField)}</th>${cols.map(col => `<th>${escapeHTML(col)}</th>`).join('')}<th>总计</th></tr></thead><tbody>${body}<tr class="total-row"><th>总计</th>${colTotals.map(value => `<td>${value.toLocaleString('zh-CN', { maximumFractionDigits: 2 })}</td>`).join('')}<td>${grandTotal.toLocaleString('zh-CN', { maximumFractionDigits: 2 })}</td></tr></tbody></table></div>`
}

function renderInspector(widget) {
  const source = sourceById(widget.dataSourceId)
  const sourceOptions = state.dataSources.map(item => `<option value="${item.id}" ${item.id === widget.dataSourceId ? 'selected' : ''}>${escapeHTML(item.name)}</option>`).join('')
  const optionsFor = selected => orderedFields(source).map(field => `<option value="${escapeHTML(field.name)}" ${field.name === selected ? 'selected' : ''}>${escapeHTML(field.name)} (${field.type})</option>`).join('')
  const numberOptionsFor = selected => orderedFields(source).filter(field => field.type === 'number').map(field => `<option value="${escapeHTML(field.name)}" ${field.name === selected ? 'selected' : ''}>${escapeHTML(field.name)}</option>`).join('') || optionsFor(selected)
  const isCombo = widget.type === 'combo'
  const isDateDimension = sourceField(source, widget.x)?.type === 'date'
  const tableFields = orderedFields(source).map(field => `
    <label class="field-check">
      <input type="checkbox" name="visibleFields" value="${escapeHTML(field.name)}" ${(widget.visibleFields?.length ? widget.visibleFields : source.fields.map(item => item.name)).includes(field.name) ? 'checked' : ''}>
      <span>${escapeHTML(field.name)} (${field.type})</span>
    </label>
  `).join('')
  return `<h3>属性</h3><form id="inspector" class="inspector">
    <label>绑定数据源<span>这个图使用哪一张表</span><select name="dataSourceId">${sourceOptions}</select></label>
    <label>图表标题<span>显示在图表左上角</span><input name="title" value="${escapeHTML(widget.title)}"></label>
    <label>图表类型<span>选择要展示的图表样式</span><select name="type">${chartTypes.map(item => `<option value="${item.type}" ${item.type === widget.type ? 'selected' : ''}>${item.name}</option>`).join('')}</select></label>
    <label>分类字段<span>决定横轴或分组，例如地区、品类、日期</span><select name="x">${optionsFor(widget.x)}</select></label>
    ${widget.type === 'pivot' ? `<label>透视表列字段<span>类似 Excel 透视表的“列”区域</span><select name="pivotColumn">${optionsFor(widget.pivotColumn)}</select></label>` : `<input type="hidden" name="pivotColumn" value="${escapeHTML(widget.pivotColumn || widget.x)}">`}
    ${isDateDimension ? `<label>时间汇总方式<span>把日期按年、季度、月或日合并统计</span><select name="timeGroup"><option value="auto" ${widget.timeGroup === 'auto' ? 'selected' : ''}>自动，默认按月</option><option value="raw" ${widget.timeGroup === 'raw' ? 'selected' : ''}>不汇总，保持原日期</option><option value="year" ${widget.timeGroup === 'year' ? 'selected' : ''}>按年</option><option value="quarter" ${widget.timeGroup === 'quarter' ? 'selected' : ''}>按季度</option><option value="month" ${widget.timeGroup === 'month' ? 'selected' : ''}>按月</option><option value="day" ${widget.timeGroup === 'day' ? 'selected' : ''}>按日</option></select></label>` : '<input type="hidden" name="timeGroup" value="raw">'}
    <label>统计字段<span>要计算的数字字段，例如销售额、订单数、利润</span><select name="y">${numberOptionsFor(widget.y)}</select></label>
    <label>统计方式<span>决定数字如何汇总</span><select name="aggregation">${aggregations.map(([value, text]) => `<option value="${value}" ${value === widget.aggregation ? 'selected' : ''}>${text}</option>`).join('')}</select></label>
    ${isCombo ? `<label>第二统计字段<span>只用于组合图，会显示成另一条线</span><select name="y2">${numberOptionsFor(widget.y2)}</select></label><label>第二统计方式<span>第二统计字段的汇总方式</span><select name="aggregation2">${aggregations.map(([value, text]) => `<option value="${value}" ${value === widget.aggregation2 ? 'selected' : ''}>${text}</option>`).join('')}</select></label>` : `<input type="hidden" name="y2" value="${escapeHTML(widget.y2)}"><input type="hidden" name="aggregation2" value="${escapeHTML(widget.aggregation2)}">`}
    <label>排序依据<span>决定图表中的分类按什么排序</span><select name="sortBy"><option value="x" ${widget.sortBy !== 'y' ? 'selected' : ''}>按分类字段排序</option><option value="y" ${widget.sortBy === 'y' ? 'selected' : ''}>按统计值排序</option></select></label>
    <label>排序方向<span>升序从小到大，降序从大到小</span><select name="sortDir"><option value="asc" ${widget.sortDir !== 'desc' ? 'selected' : ''}>升序</option><option value="desc" ${widget.sortDir === 'desc' ? 'selected' : ''}>降序</option></select></label>
    ${widget.type === 'table' ? `<div class="field-checks"><strong>数据表显示列</strong><span>勾选需要显示的字段列</span>${tableFields}</div>` : ''}
    <label>最多显示几项<span>分类太多时，只显示前面这些项</span><input name="limit" type="number" min="1" max="200" value="${widget.limit}"></label>
    <label>图表宽度<span>占画布 12 栏中的几栏</span><input name="width" type="number" min="3" max="12" value="${widget.width || 6}"></label>
    <label>图表高度<span>图表卡片高度，单位 px</span><input name="height" type="number" min="260" max="900" value="${widget.height || 360}"></label>
  </form>`
}

function mountCharts() {
  document.querySelectorAll('[data-chart]').forEach(node => {
    const widget = state.widgets.find(item => item.id === node.dataset.chart)
    if (!widget || validateWidget(widget)) return
    const instance = echarts.init(node)
    instance.setOption(chartOption(widget), true)
    mountedCharts.set(widget.id, instance)
  })
}

function bindEvents() {
  document.getElementById('addSourceInput').onchange = event => addSource(event.target.files[0])
  document.getElementById('relationBtn').onclick = () => {
    if (state.dataSources.length < 2) {
      alert('至少需要两个数据源才能创建关联数据源')
      return
    }
    relationModalOpen = true
    render()
  }
  document.getElementById('resetBtn').onclick = () => {
    localStorage.removeItem(STORE_KEY)
    state = createInitialState()
    saveState()
    render()
  }
  document.querySelectorAll('[data-source]').forEach(node => {
    node.onclick = event => {
      if (event.target.closest('[data-replace-source]')) return
      state.activeSourceId = node.dataset.source
      saveState()
      render()
    }
  })
  document.querySelectorAll('[data-replace-source]').forEach(input => {
    input.onchange = event => replaceSource(input.dataset.replaceSource, event.target.files[0])
  })
  document.querySelectorAll('[data-delete-source]').forEach(button => {
    button.onclick = event => {
      event.stopPropagation()
      deleteSource(button.dataset.deleteSource)
    }
  })
  document.querySelectorAll('[data-add]').forEach(button => {
    button.onclick = () => {
      const source = activeSource()
      const widget = createWidget({ type: button.dataset.add, title: chartTypes.find(item => item.type === button.dataset.add).name }, source)
      state.widgets.push(widget)
      state.selectedId = widget.id
      saveState()
      render()
    }
  })
  document.querySelectorAll('[data-select]').forEach(card => {
    card.onclick = event => {
      if (event.target.closest('[data-delete]')) return
      state.selectedId = card.dataset.select
      saveState()
      render()
    }
  })
  document.querySelectorAll('[data-delete]').forEach(button => {
    button.onclick = () => {
      state.widgets = state.widgets.filter(widget => widget.id !== button.dataset.delete)
      if (state.selectedId === button.dataset.delete) state.selectedId = state.widgets[0]?.id || null
      saveState()
      render()
    }
  })
  document.getElementById('inspector')?.addEventListener('change', updateSelected)
  document.getElementById('closeRelationModal')?.addEventListener('click', closeRelationModal)
  document.getElementById('cancelRelation')?.addEventListener('click', closeRelationModal)
  document.getElementById('relationForm')?.addEventListener('submit', submitRelationForm)
  document.getElementById('leftSourceSelect')?.addEventListener('change', refreshRelationFields)
  document.getElementById('rightSourceSelect')?.addEventListener('change', refreshRelationFields)

  document.querySelectorAll('[data-slicer-trigger]').forEach(btn => {
    btn.onclick = event => {
      event.stopPropagation()
      const id = btn.dataset.slicerTrigger
      openSlicerId = openSlicerId === id ? null : id
      render()
    }
  })
  document.querySelectorAll('.slicer-popover').forEach(pop => {
    pop.onclick = event => event.stopPropagation()
  })
  document.querySelectorAll('.slicer-popover-list input[type=checkbox]').forEach(cb => {
    cb.onchange = () => {
      const dimId = cb.closest('.slicer').querySelector('[data-slicer-trigger]').dataset.slicerTrigger
      const checked = [...cb.closest('.slicer-popover-list').querySelectorAll('input:checked')].map(x => x.value)
      state.filters[dimId] = checked
      saveState()
      render()
    }
  })
  document.querySelectorAll('[data-slicer-all]').forEach(b => {
    b.onclick = () => {
      const dim = state.dimensions.find(d => d.id === b.dataset.slicerAll)
      if (dim) {
        state.filters[dim.id] = slicerCandidates(dim)
        saveState()
        render()
      }
    }
  })
  document.querySelectorAll('[data-slicer-clear]').forEach(b => {
    b.onclick = () => {
      state.filters[b.dataset.slicerClear] = []
      saveState()
      render()
    }
  })
  document.querySelector('[data-filter-reset]')?.addEventListener('click', () => {
    state.dimensions.forEach(d => { state.filters[d.id] = [] })
    saveState()
    render()
  })

  document.querySelector('[data-new-dimension]')?.addEventListener('click', openDimensionCreate)
  document.querySelectorAll('[data-edit-dimension]').forEach(b => {
    b.onclick = e => { e.stopPropagation(); openDimensionEdit(b.dataset.editDimension) }
  })
  document.querySelectorAll('[data-delete-dimension]').forEach(b => {
    b.onclick = e => { e.stopPropagation(); deleteDimension(b.dataset.deleteDimension) }
  })
  document.getElementById('closeDimensionModal')?.addEventListener('click', closeDimensionModal)
  document.getElementById('cancelDimension')?.addEventListener('click', closeDimensionModal)
  document.getElementById('dimensionBackdrop')?.addEventListener('click', event => {
    if (event.target.id === 'dimensionBackdrop') closeDimensionModal()
  })
  document.getElementById('dimensionForm')?.addEventListener('submit', submitDimensionForm)
}

async function addSource(file) {
  if (!file) return
  try {
    const rows = await readFile(file)
    const name = prompt('给这张表起个数据源名称', file.name.replace(/\.[^.]+$/, '')) || file.name
    const source = createDataSource(rows, name)
    state.dataSources.push(source)
    state.activeSourceId = source.id
    saveState()
    render()
  } catch (error) {
    alert(error.message)
  }
}

async function replaceSource(sourceId, file) {
  if (!file) return
  try {
    const old = sourceById(sourceId)
    const rows = await readFile(file)
    const next = createDataSource(rows, old.name)
    next.id = old.id
    next.fieldOrder = [
      ...(old.fieldOrder || []).filter(name => next.fields.some(field => field.name === name)),
      ...next.fields.map(field => field.name).filter(name => !(old.fieldOrder || []).includes(name)),
    ]
    state.dimensions = (state.dimensions || []).map(dim => {
      if (!dim.links?.[sourceId]) return dim
      const linked = dim.links[sourceId]
      if (next.fields.some(field => field.name === linked)) return dim
      const nextLinks = { ...dim.links }
      delete nextLinks[sourceId]
      return { ...dim, links: nextLinks }
    })
    state.dataSources = state.dataSources.map(source => source.id === sourceId ? next : source)
    saveState()
    render()
    alert(`已更新「${old.name}」，绑定它的图表会自动刷新。`)
  } catch (error) {
    alert(error.message)
  }
}

function deleteSource(sourceId) {
  if (state.dataSources.length <= 1) {
    alert('至少保留一个数据源')
    return
  }
  const source = sourceById(sourceId)
  const usedCount = state.widgets.filter(widget => widget.dataSourceId === sourceId).length
  const message = usedCount
    ? `「${source.name}」正在被 ${usedCount} 个图表使用。删除数据源会同时删除这些图表，确定继续？`
    : `确定删除数据源「${source.name}」？`
  if (!confirm(message)) return
  state.dataSources = state.dataSources.filter(item => item.id !== sourceId)
  state.widgets = state.widgets.filter(widget => widget.dataSourceId !== sourceId)
  state.dimensions = (state.dimensions || []).map(dim => {
    if (!dim.links?.[sourceId]) return dim
    const nextLinks = { ...dim.links }
    delete nextLinks[sourceId]
    return { ...dim, links: nextLinks }
  })
  if (state.activeSourceId === sourceId) state.activeSourceId = state.dataSources[0]?.id || null
  if (!state.widgets.some(widget => widget.id === state.selectedId)) state.selectedId = state.widgets[0]?.id || null
  saveState()
  render()
}

function closeRelationModal() {
  relationModalOpen = false
  render()
}

function openDimensionCreate() {
  dimensionModalData = { id: uid(), name: '', links: {} }
  render()
}

function openDimensionEdit(id) {
  const dim = state.dimensions.find(d => d.id === id)
  if (!dim) return
  dimensionModalData = { id: dim.id, name: dim.name, links: { ...dim.links } }
  render()
}

function closeDimensionModal() {
  dimensionModalData = null
  render()
}

function submitDimensionForm(event) {
  event.preventDefault()
  if (!dimensionModalData) return
  const data = new FormData(event.currentTarget)
  const name = (data.get('name') || '').trim()
  if (!name) return alert('请输入维度名称')
  const links = {}
  for (const source of state.dataSources) {
    const v = data.get(`link_${source.id}`)
    if (v) links[source.id] = v
  }
  const entry = { id: dimensionModalData.id, name, links }
  const idx = state.dimensions.findIndex(d => d.id === entry.id)
  if (idx >= 0) state.dimensions[idx] = entry
  else state.dimensions.push(entry)
  state.filters[entry.id] = state.filters[entry.id] || []
  dimensionModalData = null
  saveState()
  render()
}

function deleteDimension(id) {
  const dim = state.dimensions.find(d => d.id === id)
  if (!dim) return
  if (!confirm(`删除维度「${dim.name}」？顶部对应的筛选器也会一起移除，已保存的图表配置不受影响。`)) return
  state.dimensions = state.dimensions.filter(d => d.id !== id)
  delete state.filters[id]
  if (openSlicerId === id) openSlicerId = null
  saveState()
  render()
}

function refreshRelationFields() {
  const left = sourceById(document.getElementById('leftSourceSelect').value)
  const right = sourceById(document.getElementById('rightSourceSelect').value)
  document.getElementById('leftKeySelect').innerHTML = orderedFields(left).map(field => `<option value="${escapeHTML(field.name)}">${escapeHTML(field.name)} (${field.type})</option>`).join('')
  document.getElementById('rightKeySelect').innerHTML = orderedFields(right).map(field => `<option value="${escapeHTML(field.name)}">${escapeHTML(field.name)} (${field.type})</option>`).join('')
}

function submitRelationForm(event) {
  event.preventDefault()
  const data = new FormData(event.currentTarget)
  const left = sourceById(data.get('leftSourceId'))
  const right = sourceById(data.get('rightSourceId'))
  const leftKey = data.get('leftKey')
  const rightKey = data.get('rightKey')
  const name = data.get('name').trim() || `${left.name}_关联_${right.name}`

  if (!left || !right || left.id === right.id) {
    alert('请选择两个不同的数据源')
    return
  }
  if (!leftKey || !rightKey) {
    alert('请选择关联字段')
    return
  }

  const rightMap = new Map(right.rows.map(row => [String(row[rightKey] ?? ''), row]))
  const rows = left.rows.map(leftRow => {
    const rightRow = rightMap.get(String(leftRow[leftKey] ?? '')) || {}
    const merged = { ...leftRow }
    Object.keys(rightRow).forEach(key => {
      if (key === rightKey) return
      const nextKey = Object.prototype.hasOwnProperty.call(merged, key) ? `${right.name}.${key}` : key
      merged[nextKey] = rightRow[key]
    })
    return merged
  })

  const source = createDataSource(rows, name)
  source.relation = { leftSourceId: left.id, rightSourceId: right.id, leftKey, rightKey }
  state.dataSources.push(source)
  state.activeSourceId = source.id
  relationModalOpen = false
  saveState()
  render()
}

function updateSelected(event) {
  const form = event.currentTarget
  const widget = state.widgets.find(item => item.id === state.selectedId)
  if (!widget) return
  const data = new FormData(form)
  const source = sourceById(data.get('dataSourceId'))
  const nextSource = sourceById(data.get('dataSourceId'))
  const sourceChanged = widget.dataSourceId !== data.get('dataSourceId')
  const fallback = createWidget({}, nextSource)
  const visibleFields = data.getAll('visibleFields')
  Object.assign(widget, {
    ...(sourceChanged ? fallback : {}),
    dataSourceId: data.get('dataSourceId'),
    title: data.get('title') || widget.title || '未命名',
    type: data.get('type'),
    x: sourceChanged ? fallback.x : data.get('x'),
    pivotColumn: sourceChanged ? fallback.pivotColumn : data.get('pivotColumn'),
    y: sourceChanged ? fallback.y : data.get('y'),
    y2: sourceChanged ? fallback.y2 : data.get('y2'),
    aggregation: data.get('aggregation'),
    aggregation2: data.get('aggregation2'),
    timeGroup: data.get('timeGroup'),
    sortBy: data.get('sortBy') || 'x',
    sortDir: data.get('sortDir') || 'asc',
    visibleFields: sourceChanged ? source.fields.map(field => field.name) : visibleFields.length ? visibleFields : widget.visibleFields,
    limit: Number(data.get('limit') || 20),
    width: Number(data.get('width') || 6),
    height: Number(data.get('height') || 360),
  })
  saveState()
  render()
}

window.addEventListener('resize', () => mountedCharts.forEach(chart => chart.resize()))

document.addEventListener('click', event => {
  if (openSlicerId && !event.target.closest('.slicer')) {
    openSlicerId = null
    render()
  }
})

saveState()
render()
