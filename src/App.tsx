import ExcelJS from 'exceljs'
import { useMemo, useState } from 'react'
import './App.css'

type LoanType = '首贷' | '复贷'
type SheetKey =
  | 'firstLoan'
  | 'repeatLoan'
  | 'firstConversion'
  | 'repeatConversion'
  | 'overdue'
type ValueFormat = 'integer' | 'decimal' | 'rate'

type FieldDefinition = {
  key: string
  label: string
  scope: string
  format: ValueFormat
}

type AppGroup = {
  title: string
  sourceApp: string
  fields: FieldDefinition[]
}

type SheetConfig = {
  key: SheetKey
  title: string
  groups: AppGroup[]
  sourceFiles: SourceFileKey[]
}

type SourceFileKey = 'loan' | 'install' | 'success' | 'settlement' | 'overdue' | 'audit'

type LoanRecord = {
  dateKey: string
  appName: string
  loanType: string
  orders: number
  averageTicket: number
  amount: number
  receivableFee: number
  principalDue: number
}

type InstallRecord = {
  dateKey: string
  appName: string
  reinstallType: string
  installs: number
  registrations: number
  liveCertifications: number
  creditGrantedUsers: number
  applicationUsers: number
  passedUsers: number
}

type SuccessRecord = {
  dateKey: string
  appName: string
  loanType: string
  successRate: number
}

type SettlementRecord = {
  dateKey: string
  appName: string
  applicationRateT0: number
  applicationRateT3: number
}

type AuditRecord = {
  dateKey: string
  appName: string
  loanType: string
  firstRiskPassRate: number
}

type OverdueRecord = {
  dateKey: string
  appName: string
  loanType: string
  d1PrincipalInterestOverdueRate: number | null
}

type SheetData = Record<string, Record<string, number | null>>
type SelectionPoint = { row: number; col: number }
type Selection = { start: SelectionPoint; end: SelectionPoint }

type TableCell = {
  value: string
  colSpan?: number
  className?: string
}

type TableRow = {
  cells: TableCell[]
}

const LOAN_FIELDS: FieldDefinition[] = [
  { key: 'orders', label: '单量', scope: '放款订单', format: 'integer' },
  { key: 'averageTicket', label: '件均', scope: '放款件均', format: 'decimal' },
  { key: 'amount', label: '规模  ', scope: '放款金额', format: 'integer' },
  { key: 'feeRate', label: '综合息费', scope: '按应收费用计算', format: 'rate' },
]

const CREDIT_FIELDS: FieldDefinition[] = [
  { key: 'installs', label: '安装', scope: '安装量', format: 'integer' },
  { key: 'registerRate', label: '注册率', scope: '注册/安装', format: 'rate' },
  { key: 'submitCreditRate', label: '提交授信率', scope: '活体/注册', format: 'rate' },
  { key: 'creditGrantedRate', label: '授信获额率', scope: '授信/活体', format: 'rate' },
  { key: 'withdrawRate', label: '获额提现率', scope: '申请/授信', format: 'rate' },
  { key: 'loanRate', label: '放款率', scope: '首贷放款率', format: 'rate' },
]

const PLA_CREDIT_FIELDS: FieldDefinition[] = [
  ...CREDIT_FIELDS.slice(0, 5),
  { key: 'passRate', label: '通过率', scope: '通过/申请', format: 'rate' },
  CREDIT_FIELDS[5],
]

const SIMPLE_CONVERSION_FIELDS: FieldDefinition[] = [
  { key: 'installs', label: '安装', scope: '安装量', format: 'integer' },
  { key: 'registerRate', label: '注册率', scope: '注册/安装', format: 'rate' },
  { key: 'applicationRate', label: '申请率', scope: '申请/注册', format: 'rate' },
  { key: 'loanRate', label: '放款率', scope: '首贷放款率', format: 'rate' },
]

const REPEAT_CONVERSION_FIELDS: FieldDefinition[] = [
  { key: 'settlementT0', label: '结清申请率T0', scope: '结清申请率', format: 'rate' },
  { key: 'firstAuditPassRate', label: '首次审核通过率', scope: '', format: 'rate' },
  { key: 'repeatLoanSuccessRate', label: '放款率', scope: '复贷放款率', format: 'rate' },
  { key: 'settlementT3', label: '结清申请率T3', scope: '', format: 'rate' },
]

const OVERDUE_FIELDS: FieldDefinition[] = [
  { key: 'firstOverdueRate', label: '首贷D1本息逾期', scope: '', format: 'rate' },
  { key: 'repeatOverdueRate', label: '复贷D1本息逾期', scope: '', format: 'rate' },
]

const withFields = (groups: Omit<AppGroup, 'fields'>[], fields: FieldDefinition[]) =>
  groups.map((group) => ({ ...group, fields }))

const LOAN_GROUPS = [
  { title: 'Viva', sourceApp: 'viva' },
  { title: 'PM', sourceApp: 'paramia' },
  { title: 'PLA', sourceApp: 'plapla' },
  { title: 'lalanita', sourceApp: 'lalanita' },
  { title: 'Arre', sourceApp: 'arrecredi' },
  { title: 'FF', sourceApp: 'facilfondo' },
  { title: 'SuperPWA', sourceApp: 'superpwa' },
]

const REPEAT_GROUPS = [
  { title: 'Super', sourceApp: 'super' },
  ...LOAN_GROUPS,
]

const SHEETS: SheetConfig[] = [
  {
    key: 'firstLoan',
    title: '放款日监控（首贷）',
    groups: withFields(LOAN_GROUPS, LOAN_FIELDS),
    sourceFiles: ['loan'],
  },
  {
    key: 'repeatLoan',
    title: '放款日监控（复贷）',
    groups: withFields(REPEAT_GROUPS, LOAN_FIELDS),
    sourceFiles: ['loan'],
  },
  {
    key: 'firstConversion',
    title: '首贷转化日监控',
    sourceFiles: ['install', 'success'],
    groups: [
      { title: 'Viva', sourceApp: 'viva', fields: CREDIT_FIELDS },
      { title: 'pla', sourceApp: 'plapla', fields: PLA_CREDIT_FIELDS },
      { title: 'pm', sourceApp: 'paramia', fields: SIMPLE_CONVERSION_FIELDS },
      { title: 'LaLANITA', sourceApp: 'lalanita', fields: SIMPLE_CONVERSION_FIELDS },
      { title: 'arrecredi', sourceApp: 'arrecredi', fields: SIMPLE_CONVERSION_FIELDS },
      { title: 'FF', sourceApp: 'facilfondo', fields: SIMPLE_CONVERSION_FIELDS },
    ],
  },
  {
    key: 'repeatConversion',
    title: '复贷转化日监控',
    groups: withFields(REPEAT_GROUPS, REPEAT_CONVERSION_FIELDS),
    sourceFiles: ['settlement', 'success', 'audit'],
  },
  {
    key: 'overdue',
    title: '逾期日监控',
    sourceFiles: ['overdue'],
    groups: withFields(
      [
        { title: 'Super', sourceApp: 'super' },
        { title: 'Viva', sourceApp: 'viva' },
        { title: 'Para mia', sourceApp: 'paramia' },
        { title: 'Pla pla', sourceApp: 'plapla' },
        { title: 'lalanita(安卓）', sourceApp: 'lalanita' },
        { title: 'Arrecredi', sourceApp: 'arrecredi' },
        { title: 'lalanita(ios)', sourceApp: 'lalanita-ios' },
        { title: 'SpPWA', sourceApp: 'superpwa' },
        { title: 'Facilfondo', sourceApp: 'facilfondo' },
      ],
      OVERDUE_FIELDS,
    ),
  },
]

const SOURCE_LABELS: Record<SourceFileKey, string> = {
  loan: '1放款文件',
  install: '2安装文件',
  success: '3放款成功率文件',
  settlement: '4结清数据文件',
  overdue: '5逾期率文件',
  audit: '6审核数据文件',
}

const normalizeHeader = (value: unknown) => String(value ?? '').trim().replace(/\s+/g, '')

const excelSerialToDateKey = (serial: number) => {
  const utcDays = Math.floor(serial - 25569)
  const date = new Date(utcDays * 86400 * 1000)
  return date.toISOString().slice(0, 10)
}

const isValidDateKey = (dateKey: string) => /^\d{4}-\d{2}-\d{2}$/.test(dateKey)

const addDays = (dateKey: string, days: number) => {
  if (!isValidDateKey(dateKey)) {
    return ''
  }
  const date = new Date(`${dateKey}T00:00:00Z`)
  date.setUTCDate(date.getUTCDate() + days)
  return date.toISOString().slice(0, 10)
}

const normalizeDateKey = (value: unknown) => {
  if (typeof value === 'number') {
    return excelSerialToDateKey(value)
  }
  if (value instanceof Date) {
    return value.toISOString().slice(0, 10)
  }
  if (value && typeof value === 'object') {
    return ''
  }

  const text = String(value ?? '').trim()
  if (!text) {
    return ''
  }
  if (/^\d+(\.\d+)?$/.test(text)) {
    return excelSerialToDateKey(Number(text))
  }

  const normalized = text.replace(/[./]/g, '-')
  const parsed = new Date(normalized)
  if (!Number.isNaN(parsed.getTime())) {
    return parsed.toISOString().slice(0, 10)
  }

  return text
}

const numberFromCell = (value: unknown): number => {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : 0
  }
  if (value instanceof Date) {
    return 0
  }
  if (value && typeof value === 'object' && 'result' in value) {
    return numberFromCell((value as { result?: unknown }).result)
  }
  const text = String(value ?? '').replace(/,/g, '').trim()
  if (!text || text === '-' || text === 'Infinity') {
    return 0
  }
  const parsed = Number(text)
  return Number.isFinite(parsed) ? parsed : 0
}

const nullableNumberFromCell = (value: unknown): number | null => {
  const text = String(value ?? '').trim()
  if (!text || text === '-') {
    return null
  }
  return numberFromCell(value)
}

const divide = (numerator: number, denominator: number) =>
  denominator > 0 ? numerator / denominator : null

const formatNumber = (value: number | null, format: ValueFormat) => {
  if (value === null || !Number.isFinite(value)) {
    return ''
  }
  if (value >= 0 && value <= 1) {
    return `${(value * 100).toFixed(2).replace(/0+$/, '').replace(/\.$/, '')}%`
  }
  if (format === 'integer') {
    return String(Math.round(value))
  }
  if (format === 'rate') {
    return value.toFixed(4).replace(/0+$/, '').replace(/\.$/, '')
  }
  return value.toFixed(2).replace(/0+$/, '').replace(/\.$/, '')
}

const buildHeaderMap = (worksheet: ExcelJS.Worksheet) => {
  const header = worksheet.getRow(2)
  const map = new Map<string, number>()
  header.eachCell((cell, colNumber) => {
    const label = normalizeHeader(cell.value)
    if (label) {
      map.set(label, colNumber)
    }
  })
  return map
}

const readCell = (row: ExcelJS.Row, headers: Map<string, number>, label: string) =>
  row.getCell(headers.get(label) ?? 0).value

const requireHeaders = (headers: Map<string, number>, labels: string[], fileLabel: string) => {
  const missingHeaders = labels.filter((label) => !headers.has(label))
  if (missingHeaders.length > 0) {
    throw new Error(`${fileLabel}缺少字段：${missingHeaders.join('、')}`)
  }
}

const loadWorksheet = async (file: File, sheetName: string, fileLabel: string) => {
  const workbook = new ExcelJS.Workbook()
  await workbook.xlsx.load(await file.arrayBuffer())
  const worksheet = workbook.getWorksheet(sheetName) ?? workbook.worksheets[0]
  if (!worksheet) {
    throw new Error(`没有找到可读取的${fileLabel}工作表。`)
  }
  return worksheet
}

const parseLoanWorkbook = async (file: File) => {
  const worksheet = await loadWorksheet(file, '放款日明细', '放款')
  const headers = buildHeaderMap(worksheet)
  const requiredHeaders = [
    '放款日期(day)',
    'app名称',
    '首复贷',
    '成功放款订单数',
    '件均',
    '成功放款金额',
    '应收总费用',
    '应还本金',
  ]
  requireHeaders(headers, requiredHeaders, '放款文件')

  const records: LoanRecord[] = []
  let lastDateKey = ''
  let lastAppName = ''
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= 2) return

    const dateKey = normalizeDateKey(readCell(row, headers, '放款日期(day)')) || lastDateKey
    const appName =
      String(readCell(row, headers, 'app名称') ?? '').trim().toLowerCase() || lastAppName
    const loanType = String(readCell(row, headers, '首复贷') ?? '').trim()
    if (dateKey) lastDateKey = dateKey
    if (appName) lastAppName = appName
    if (!dateKey || !appName || !loanType) return

    records.push({
      dateKey,
      appName,
      loanType,
      orders: numberFromCell(readCell(row, headers, '成功放款订单数')),
      averageTicket: numberFromCell(readCell(row, headers, '件均')),
      amount: numberFromCell(readCell(row, headers, '成功放款金额')),
      receivableFee: numberFromCell(readCell(row, headers, '应收总费用')),
      principalDue: numberFromCell(readCell(row, headers, '应还本金')),
    })
  })
  return records
}

const parseInstallWorkbook = async (file: File) => {
  const worksheet = await loadWorksheet(file, '安装日同期群用户全流程转化漏斗', '安装')
  const headers = buildHeaderMap(worksheet)
  const requiredHeaders = [
    '安装日期(day)',
    'app名称',
    '是否重安装',
    '安装设备数',
    '注册数',
    '活体认证数',
    '成功授信用户数',
    '申请用户数',
    '通过用户数',
  ]
  requireHeaders(headers, requiredHeaders, '安装文件')

  const records: InstallRecord[] = []
  let lastDateKey = ''
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= 2) return
    const dateKey = normalizeDateKey(readCell(row, headers, '安装日期(day)')) || lastDateKey
    const appName = String(readCell(row, headers, 'app名称') ?? '').trim().toLowerCase()
    const reinstallType = String(readCell(row, headers, '是否重安装') ?? '').trim()
    if (dateKey) lastDateKey = dateKey
    if (!dateKey || !appName) return

    records.push({
      dateKey,
      appName,
      reinstallType,
      installs: numberFromCell(readCell(row, headers, '安装设备数')),
      registrations: numberFromCell(readCell(row, headers, '注册数')),
      liveCertifications: numberFromCell(readCell(row, headers, '活体认证数')),
      creditGrantedUsers: numberFromCell(readCell(row, headers, '成功授信用户数')),
      applicationUsers: numberFromCell(readCell(row, headers, '申请用户数')),
      passedUsers: numberFromCell(readCell(row, headers, '通过用户数')),
    })
  })
  return records
}

const parseSuccessWorkbook = async (file: File) => {
  const worksheet = await loadWorksheet(file, '放款结果分布', '放款成功率')
  const headers = buildHeaderMap(worksheet)
  const requiredHeaders = ['日期(day)', 'app名称', '首复贷', '放款成功率']
  requireHeaders(headers, requiredHeaders, '放款成功率文件')

  const records: SuccessRecord[] = []
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= 2) return
    const dateKey = normalizeDateKey(readCell(row, headers, '日期(day)'))
    const appName = String(readCell(row, headers, 'app名称') ?? '').trim().toLowerCase()
    const loanType = String(readCell(row, headers, '首复贷') ?? '').trim()
    if (!dateKey || !appName || !loanType) return
    records.push({
      dateKey,
      appName,
      loanType,
      successRate: numberFromCell(readCell(row, headers, '放款成功率')),
    })
  })
  return records
}

const parseSettlementWorkbook = async (file: File) => {
  const worksheet = await loadWorksheet(file, '结清转化漏斗', '结清')
  const headers = buildHeaderMap(worksheet)
  const requiredHeaders = ['结清日期(day)', 'app名称', '结清申请率_t0', '结清申请率_t3']
  requireHeaders(headers, requiredHeaders, '结清数据文件')

  const records: SettlementRecord[] = []
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= 2) return
    const dateKey = normalizeDateKey(readCell(row, headers, '结清日期(day)'))
    const appName = String(readCell(row, headers, 'app名称') ?? '').trim().toLowerCase()
    if (!dateKey || !appName) return
    records.push({
      dateKey,
      appName,
      applicationRateT0: numberFromCell(readCell(row, headers, '结清申请率_t0')),
      applicationRateT3: numberFromCell(readCell(row, headers, '结清申请率_t3')),
    })
  })
  return records
}

const parseAuditWorkbook = async (file: File) => {
  const worksheet = await loadWorksheet(file, '审核详情表', '审核')
  const headers = buildHeaderMap(worksheet)
  const requiredHeaders = ['申请日期(day)', 'app名称', '首复贷', '风控首次审核通过率']
  requireHeaders(headers, requiredHeaders, '审核数据文件')

  const records: AuditRecord[] = []
  let lastDateKey = ''
  let lastAppName = ''
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= 2) return
    const dateKey = normalizeDateKey(readCell(row, headers, '申请日期(day)')) || lastDateKey
    const appName =
      String(readCell(row, headers, 'app名称') ?? '').trim().toLowerCase() || lastAppName
    const loanType = String(readCell(row, headers, '首复贷') ?? '').trim()
    if (dateKey) lastDateKey = dateKey
    if (appName) lastAppName = appName
    if (!dateKey || !appName || !loanType) return
    records.push({
      dateKey,
      appName,
      loanType,
      firstRiskPassRate: numberFromCell(readCell(row, headers, '风控首次审核通过率')),
    })
  })
  return records
}

const parseOverdueWorkbook = async (file: File) => {
  const worksheet = await loadWorksheet(file, '到期及逾期', '逾期')
  const headers = buildHeaderMap(worksheet)
  const requiredHeaders = ['应还日(day)', 'app名称', '首复贷', 'd1本息逾期率']
  requireHeaders(headers, requiredHeaders, '逾期率文件')

  const records: OverdueRecord[] = []
  let lastDateKey = ''
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= 2) return
    const dateKey = normalizeDateKey(readCell(row, headers, '应还日(day)')) || lastDateKey
    const appName = String(readCell(row, headers, 'app名称') ?? '').trim().toLowerCase()
    const loanType = String(readCell(row, headers, '首复贷') ?? '').trim()
    if (dateKey) lastDateKey = dateKey
  if (!isValidDateKey(dateKey) || !appName || !loanType || appName === '总计') return
    records.push({
      dateKey,
      appName,
      loanType,
      d1PrincipalInterestOverdueRate: nullableNumberFromCell(
        readCell(row, headers, 'd1本息逾期率'),
      ),
    })
  })
  return records
}

const aggregateLoanSheetData = (
  records: LoanRecord[],
  sheet: SheetConfig,
  loanType: LoanType,
  selectedDate: string,
): SheetData =>
  sheet.groups.reduce<SheetData>((data, group) => {
    const matched = records.filter(
      (record) =>
        record.dateKey === selectedDate &&
        record.loanType === loanType &&
        record.appName === group.sourceApp,
    )
    const totals = matched.reduce(
      (sum, record) => ({
        orders: sum.orders + record.orders,
        amount: sum.amount + record.amount,
        receivableFee: sum.receivableFee + record.receivableFee,
        principalDue: sum.principalDue + record.principalDue,
        weightedTicket: sum.weightedTicket + record.averageTicket * record.orders,
      }),
      { orders: 0, amount: 0, receivableFee: 0, principalDue: 0, weightedTicket: 0 },
    )

    data[group.title] =
      matched.length === 0
        ? { orders: null, averageTicket: null, amount: null, feeRate: null }
        : {
            orders: totals.orders,
            averageTicket:
              totals.orders > 0 ? totals.weightedTicket / totals.orders : totals.amount,
            amount: totals.amount,
            feeRate: divide(totals.receivableFee, totals.principalDue),
          }
    return data
  }, {})

const getSuccessRate = (
  records: SuccessRecord[],
  selectedDate: string,
  sourceApp: string,
  loanType: LoanType,
) =>
  records.find(
    (record) =>
      record.dateKey === selectedDate &&
      record.appName === sourceApp &&
      record.loanType === loanType,
  )?.successRate ?? null

const aggregateFirstConversionData = (
  installRecords: InstallRecord[],
  successRecords: SuccessRecord[],
  sheet: SheetConfig,
  selectedDate: string,
): SheetData =>
  sheet.groups.reduce<SheetData>((data, group) => {
    const matched = installRecords.filter(
      (record) =>
        record.dateKey === selectedDate &&
        record.appName === group.sourceApp &&
        (!record.reinstallType || record.reinstallType === '新安装'),
    )
    const totals = matched.reduce(
      (sum, record) => ({
        installs: sum.installs + record.installs,
        registrations: sum.registrations + record.registrations,
        liveCertifications: sum.liveCertifications + record.liveCertifications,
        creditGrantedUsers: sum.creditGrantedUsers + record.creditGrantedUsers,
        applicationUsers: sum.applicationUsers + record.applicationUsers,
        passedUsers: sum.passedUsers + record.passedUsers,
      }),
      {
        installs: 0,
        registrations: 0,
        liveCertifications: 0,
        creditGrantedUsers: 0,
        applicationUsers: 0,
        passedUsers: 0,
      },
    )
    const loanRate = getSuccessRate(successRecords, selectedDate, group.sourceApp, '首贷')

    data[group.title] =
      matched.length === 0 && loanRate === null
        ? Object.fromEntries(group.fields.map((field) => [field.key, null]))
        : {
            installs: matched.length === 0 ? null : totals.installs,
            registerRate: divide(totals.registrations, totals.installs),
            submitCreditRate: divide(totals.liveCertifications, totals.registrations),
            creditGrantedRate: divide(totals.creditGrantedUsers, totals.liveCertifications),
            withdrawRate: divide(totals.applicationUsers, totals.creditGrantedUsers),
            applicationRate: divide(totals.applicationUsers, totals.registrations),
            passRate: divide(totals.passedUsers, totals.applicationUsers),
            loanRate,
          }
    return data
  }, {})

const aggregateRepeatConversionData = (
  settlementRecords: SettlementRecord[],
  successRecords: SuccessRecord[],
  auditRecords: AuditRecord[],
  sheet: SheetConfig,
  selectedDate: string,
): SheetData =>
  sheet.groups.reduce<SheetData>((data, group) => {
    const settlementT0 = settlementRecords.find(
      (record) => record.dateKey === selectedDate && record.appName === group.sourceApp,
    )
    const settlementT3 = settlementRecords.find(
      (record) => record.dateKey === addDays(selectedDate, -3) && record.appName === group.sourceApp,
    )
    const audit = auditRecords.find(
      (record) =>
        record.dateKey === selectedDate &&
        record.appName === group.sourceApp &&
        record.loanType === '复贷',
    )
    const repeatLoanSuccessRate = getSuccessRate(
      successRecords,
      selectedDate,
      group.sourceApp,
      '复贷',
    )

    data[group.title] = {
      settlementT0: settlementT0?.applicationRateT0 ?? null,
      firstAuditPassRate: audit?.firstRiskPassRate ?? null,
      repeatLoanSuccessRate,
      settlementT3: settlementT3?.applicationRateT3 ?? null,
    }
    return data
  }, {})

const aggregateOverdueData = (
  overdueRecords: OverdueRecord[],
  sheet: SheetConfig,
  selectedDate: string,
): SheetData =>
  sheet.groups.reduce<SheetData>((data, group) => {
    const first = overdueRecords.find(
      (record) =>
        record.dateKey === selectedDate &&
        record.appName === group.sourceApp &&
        record.loanType === '首贷',
    )
    const repeat = overdueRecords.find(
      (record) =>
        record.dateKey === selectedDate &&
        record.appName === group.sourceApp &&
        record.loanType === '复贷',
    )

    data[group.title] = {
      firstOverdueRate: first?.d1PrincipalInterestOverdueRate ?? null,
      repeatOverdueRate: repeat?.d1PrincipalInterestOverdueRate ?? null,
    }
    return data
  }, {})

const buildTableRows = (
  sheet: SheetConfig,
  selectedDates: string[],
  sheetDataByDate: Record<string, SheetData>,
): TableRow[] => {
  const headerCells: TableCell[] = [{ value: '', className: 'corner' }]
  sheet.groups.forEach((group) => {
    headerCells.push({
      value: group.title,
      colSpan: group.fields.length,
      className: 'app-header',
    })
  })

  const metricCells: TableCell[] = [{ value: '日期', className: 'row-header' }]
  sheet.groups.forEach((group) => {
    group.fields.forEach((field) => {
      metricCells.push({ value: field.label, className: 'metric-header' })
    })
  })

  const scopeCells: TableCell[] = [{ value: '数据口径', className: 'scope-row' }]
  sheet.groups.forEach((group) => {
    group.fields.forEach((field) => {
      scopeCells.push({ value: field.scope, className: 'scope-row' })
    })
  })

  const dataRows = selectedDates.map((selectedDate) => {
    const sheetData = sheetDataByDate[selectedDate] ?? {}
    const dataCells: TableCell[] = [{ value: selectedDate, className: 'date-cell' }]
    sheet.groups.forEach((group) => {
      group.fields.forEach((field) => {
        dataCells.push({
          value: formatNumber(sheetData[group.title]?.[field.key] ?? null, field.format),
        })
      })
    })
    return { cells: dataCells }
  })

  return [{ cells: headerCells }, { cells: metricCells }, { cells: scopeCells }, ...dataRows]
}

const applyCellBorder = (cell: ExcelJS.Cell) => {
  cell.border = {
    top: { style: 'thin', color: { argb: 'FF9CA3AF' } },
    left: { style: 'thin', color: { argb: 'FF9CA3AF' } },
    bottom: { style: 'thin', color: { argb: 'FF9CA3AF' } },
    right: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  }
  cell.alignment = { horizontal: 'center', vertical: 'middle' }
}

const styleWorksheetRange = (worksheet: ExcelJS.Worksheet, rowCount: number, colCount: number) => {
  for (let rowNumber = 1; rowNumber <= rowCount; rowNumber += 1) {
    const row = worksheet.getRow(rowNumber)
    row.height = rowNumber <= 3 ? 24 : 22
    for (let colNumber = 1; colNumber <= colCount; colNumber += 1) {
      const cell = row.getCell(colNumber)
      applyCellBorder(cell)
      if (rowNumber === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEAF2FF' } }
        cell.font = { bold: true }
      } else if (rowNumber === 2) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } }
        cell.font = { bold: true }
      } else if (rowNumber === 3) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF7ED' } }
        cell.font = { bold: true, color: { argb: 'FF7C2D12' } }
      }
    }
  }
}

const addExportSheet = (
  workbook: ExcelJS.Workbook,
  sheet: SheetConfig,
  selectedDates: string[],
  sheetDataByDate: Record<string, SheetData>,
) => {
  const worksheet = workbook.addWorksheet(sheet.title)
  const colCount = 1 + sheet.groups.reduce((sum, group) => sum + group.fields.length, 0)

  worksheet.views = [{ state: 'frozen', xSplit: 1, ySplit: 3 }]
  worksheet.getColumn(1).width = 14
  for (let colNumber = 2; colNumber <= colCount; colNumber += 1) {
    worksheet.getColumn(colNumber).width = 14
  }

  let colNumber = 2
  sheet.groups.forEach((group) => {
    const startCol = colNumber
    const endCol = colNumber + group.fields.length - 1
    worksheet.getCell(1, startCol).value = group.title
    if (endCol > startCol) {
      worksheet.mergeCells(1, startCol, 1, endCol)
    }
    group.fields.forEach((field) => {
      worksheet.getCell(2, colNumber).value = field.label
      worksheet.getCell(3, colNumber).value = field.scope
      colNumber += 1
    })
  })
  worksheet.getCell(2, 1).value = '日期'
  worksheet.getCell(3, 1).value = '数据口径'

  selectedDates.forEach((selectedDate, dateIndex) => {
    const rowNumber = dateIndex + 4
    const sheetData = sheetDataByDate[selectedDate] ?? {}
    worksheet.getCell(rowNumber, 1).value = selectedDate

    let dataCol = 2
    sheet.groups.forEach((group) => {
      group.fields.forEach((field) => {
        const value = sheetData[group.title]?.[field.key] ?? null
        const cell = worksheet.getCell(rowNumber, dataCol)
        cell.value = value === null || !Number.isFinite(value) ? null : value
        if (value !== null && value >= 0 && value <= 1) {
          cell.numFmt = '0.00%'
        } else if (field.format === 'integer') {
          cell.numFmt = '0'
        } else if (field.format === 'decimal') {
          cell.numFmt = '0.00'
        }
        dataCol += 1
      })
    })
  })

  styleWorksheetRange(worksheet, selectedDates.length + 3, colCount)
}

const downloadWorkbook = async (
  selectedDates: string[],
  allSheetData: Record<SheetKey, Record<string, SheetData>>,
) => {
  const workbook = new ExcelJS.Workbook()
  workbook.creator = '业务日监控填充工具'
  workbook.created = new Date()

  SHEETS.forEach((sheet) => {
    addExportSheet(workbook, sheet, selectedDates, allSheetData[sheet.key])
  })

  const buffer = await workbook.xlsx.writeBuffer()
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  const dateSuffix = selectedDates.length === 1 ? selectedDates[0] : `${selectedDates.length}dates`
  link.href = url
  link.download = `业务日监控_${dateSuffix}.xlsx`
  link.click()
  URL.revokeObjectURL(url)
}

const expandRowsForCopy = (rows: TableRow[]) =>
  rows.map((row) =>
    row.cells.flatMap((cell) => {
      const span = cell.colSpan ?? 1
      return Array.from({ length: span }, (_, index) => (index === 0 ? cell.value : ''))
    }),
  )

const isSelected = (selection: Selection | null, row: number, col: number) => {
  if (!selection) return false
  const minRow = Math.min(selection.start.row, selection.end.row)
  const maxRow = Math.max(selection.start.row, selection.end.row)
  const minCol = Math.min(selection.start.col, selection.end.col)
  const maxCol = Math.max(selection.start.col, selection.end.col)
  return row >= minRow && row <= maxRow && col >= minCol && col <= maxCol
}

function App() {
  const [selectedDates, setSelectedDates] = useState<string[]>([
    new Date().toISOString().slice(0, 10),
  ])
  const [activeSheetKey, setActiveSheetKey] = useState<SheetKey>('firstLoan')
  const [loanRecords, setLoanRecords] = useState<LoanRecord[]>([])
  const [installRecords, setInstallRecords] = useState<InstallRecord[]>([])
  const [successRecords, setSuccessRecords] = useState<SuccessRecord[]>([])
  const [settlementRecords, setSettlementRecords] = useState<SettlementRecord[]>([])
  const [overdueRecords, setOverdueRecords] = useState<OverdueRecord[]>([])
  const [auditRecords, setAuditRecords] = useState<AuditRecord[]>([])
  const [fileNames, setFileNames] = useState<Partial<Record<SourceFileKey, string>>>({})
  const [isLoading, setIsLoading] = useState(false)
  const [message, setMessage] = useState('')
  const [selection, setSelection] = useState<Selection | null>(null)
  const [isSelecting, setIsSelecting] = useState(false)

  const activeSheet = SHEETS.find((sheet) => sheet.key === activeSheetKey) ?? SHEETS[0]

  const recordsBySource = useMemo<Record<SourceFileKey, { dateKey: string }[]>>(
    () => ({
      loan: loanRecords,
      install: installRecords,
      success: successRecords,
      settlement: settlementRecords,
      overdue: overdueRecords,
      audit: auditRecords,
    }),
    [auditRecords, installRecords, loanRecords, overdueRecords, settlementRecords, successRecords],
  )

  const availableDates = useMemo(
    () =>
      Array.from(
        new Set(
          Object.values(recordsBySource)
            .flat()
            .map((record) => record.dateKey),
        ),
      )
        .filter(isValidDateKey)
        .sort()
        .reverse(),
    [recordsBySource],
  )

  const effectiveDates = useMemo(
    () =>
      selectedDates.filter(
        (date) => isValidDateKey(date) && (availableDates.length === 0 || availableDates.includes(date)),
      ),
    [availableDates, selectedDates],
  )

  const allSheetData = useMemo(
    () =>
      SHEETS.reduce(
        (data, sheet) => ({
          ...data,
          [sheet.key]: Object.fromEntries(
            effectiveDates.map((date) => {
              let sheetData: SheetData
              if (sheet.key === 'firstLoan') {
                sheetData = aggregateLoanSheetData(loanRecords, sheet, '首贷', date)
              } else if (sheet.key === 'repeatLoan') {
                sheetData = aggregateLoanSheetData(loanRecords, sheet, '复贷', date)
              } else if (sheet.key === 'firstConversion') {
                sheetData = aggregateFirstConversionData(
                  installRecords,
                  successRecords,
                  sheet,
                  date,
                )
              } else if (sheet.key === 'repeatConversion') {
                sheetData = aggregateRepeatConversionData(
                  settlementRecords,
                  successRecords,
                  auditRecords,
                  sheet,
                  date,
                )
              } else {
                sheetData = aggregateOverdueData(overdueRecords, sheet, date)
              }
              return [date, sheetData]
            }),
          ),
        }),
        {} as Record<SheetKey, Record<string, SheetData>>,
      ),
    [
      auditRecords,
      effectiveDates,
      installRecords,
      loanRecords,
      overdueRecords,
      settlementRecords,
      successRecords,
    ],
  )

  const tableRows = useMemo(
    () => buildTableRows(activeSheet, effectiveDates, allSheetData[activeSheet.key]),
    [activeSheet, allSheetData, effectiveDates],
  )

  const copyRows = useMemo(() => expandRowsForCopy(tableRows), [tableRows])

  const missingItems = useMemo(() => {
    const hasAnyActiveSource = activeSheet.sourceFiles.some(
      (sourceFile) => recordsBySource[sourceFile].length > 0,
    )
    if (!hasAnyActiveSource) return []

    return activeSheet.groups.flatMap((group) =>
      effectiveDates
        .filter((date) =>
          Object.values(allSheetData[activeSheet.key][date]?.[group.title] ?? {}).every(
            (v) => v === null,
          ),
        )
        .map((date) => `${date} / ${activeSheet.title} / ${group.title}`),
    )
  }, [activeSheet, allSheetData, effectiveDates, recordsBySource])

  const updateDatesFromRecords = (records: { dateKey: string }[]) => {
    const newestDate = Array.from(
      new Set(records.map((record) => record.dateKey).filter(isValidDateKey)),
    )
      .sort()
      .at(-1)
    if (newestDate) {
      setSelectedDates([newestDate])
    }
  }

  const handleSourceFileChange = async (
    source: SourceFileKey,
    event: React.ChangeEvent<HTMLInputElement>,
  ) => {
    const file = event.target.files?.[0]
    if (!file) return

    setIsLoading(true)
    setMessage('')
    setSelection(null)
    setFileNames((current) => ({ ...current, [source]: file.name }))

    try {
      if (source === 'loan') {
        const records = await parseLoanWorkbook(file)
        setLoanRecords(records)
        updateDatesFromRecords(records)
        setMessage(`已读取 ${records.length} 条放款明细。`)
      } else if (source === 'install') {
        const records = await parseInstallWorkbook(file)
        setInstallRecords(records)
        updateDatesFromRecords(records)
        setActiveSheetKey('firstConversion')
        setMessage(`已读取 ${records.length} 条安装转化明细。`)
      } else if (source === 'success') {
        const records = await parseSuccessWorkbook(file)
        setSuccessRecords(records)
        updateDatesFromRecords(records)
        setMessage(`已读取 ${records.length} 条放款成功率明细。`)
      } else if (source === 'settlement') {
        const records = await parseSettlementWorkbook(file)
        setSettlementRecords(records)
        updateDatesFromRecords(records)
        setActiveSheetKey('repeatConversion')
        setMessage(`已读取 ${records.length} 条结清转化明细。`)
      } else if (source === 'overdue') {
        const records = await parseOverdueWorkbook(file)
        setOverdueRecords(records)
        updateDatesFromRecords(records)
        setActiveSheetKey('overdue')
        setMessage(`已读取 ${records.length} 条逾期率明细。`)
      } else {
        const records = await parseAuditWorkbook(file)
        setAuditRecords(records)
        updateDatesFromRecords(records)
        setMessage(`已读取 ${records.length} 条审核明细。`)
      }
    } catch (error) {
      setMessage(error instanceof Error ? error.message : `读取${SOURCE_LABELS[source]}失败。`)
    } finally {
      setIsLoading(false)
    }
  }

  const copySelection = async () => {
    if (!selection) {
      setMessage('请先拖拽选择要复制的单元格。')
      return
    }
    const minRow = Math.min(selection.start.row, selection.end.row)
    const maxRow = Math.max(selection.start.row, selection.end.row)
    const minCol = Math.min(selection.start.col, selection.end.col)
    const maxCol = Math.max(selection.start.col, selection.end.col)
    const text = copyRows
      .slice(minRow, maxRow + 1)
      .map((row) => row.slice(minCol, maxCol + 1).join('\t'))
      .join('\n')
    await navigator.clipboard.writeText(text)
    setMessage('已复制所选单元格。')
  }

  const exportWorkbook = async () => {
    if (effectiveDates.length === 0) {
      setMessage('请先上传文件并至少选择一个业务日期。')
      return
    }

    try {
      await downloadWorkbook(effectiveDates, allSheetData)
      setMessage('已导出业务日监控 Excel。')
    } catch (error) {
      setMessage(error instanceof Error ? error.message : '导出 Excel 失败。')
    }
  }

  const selectWholeSheet = () => {
    setSelection({
      start: { row: 0, col: 0 },
      end: { row: copyRows.length - 1, col: copyRows[0].length - 1 },
    })
  }

  const startSelection = (row: number, col: number) => {
    const point = { row, col }
    setSelection({ start: point, end: point })
    setIsSelecting(true)
  }

  const extendSelection = (row: number, col: number) => {
    if (!isSelecting || !selection) return
    setSelection({ ...selection, end: { row, col } })
  }

  return (
    <main className="app-shell" onMouseUp={() => setIsSelecting(false)}>
      <section className="hero-panel">
        <div>
          <p className="eyebrow">业务日监控</p>
          <h1>业务日监控填充工具</h1>
          <p className="description">
            上传各业务源 Excel，选择业务日期后生成与模板 Sheet 对齐的可复制表格。Excel
            只在浏览器本地解析，不会上传。
          </p>
        </div>
        <div className="controls">
          {(Object.keys(SOURCE_LABELS) as SourceFileKey[]).map((source) => (
            <label className="field" key={source}>
              <span>{SOURCE_LABELS[source]}</span>
              <input
                accept=".xlsx,.xls"
                type="file"
                onChange={(event) => handleSourceFileChange(source, event)}
              />
            </label>
          ))}
          <label className="field">
            <span>业务日期（可多选）</span>
            <div className="date-list">
              {availableDates.length === 0 ? (
                <span className="empty-dates">上传文件后显示可选日期</span>
              ) : (
                availableDates.map((date) => (
                  <label className="date-option" key={date}>
                    <input
                      checked={selectedDates.includes(date)}
                      type="checkbox"
                      onChange={(event) => {
                        setSelectedDates((currentDates) =>
                          event.target.checked
                            ? [...currentDates, date].sort().reverse()
                            : currentDates.filter((currentDate) => currentDate !== date),
                        )
                        setSelection(null)
                      }}
                    />
                    <span>{date}</span>
                  </label>
                ))
              )}
            </div>
            <div className="date-actions">
              <button
                type="button"
                onClick={() => {
                  setSelectedDates(availableDates)
                  setSelection(null)
                }}
              >
                全选日期
              </button>
              <button
                type="button"
                onClick={() => {
                  setSelectedDates([])
                  setSelection(null)
                }}
              >
                清空日期
              </button>
            </div>
          </label>
        </div>
      </section>

      <section className="status-panel" aria-live="polite">
        {(Object.keys(SOURCE_LABELS) as SourceFileKey[]).map((source) => (
          <div key={source}>
            <span className="label">{SOURCE_LABELS[source]}</span>
            <strong>{fileNames[source] || '尚未上传'}</strong>
          </div>
        ))}
        <div className={message.includes('缺少') || message.includes('失败') ? 'error' : ''}>
          {isLoading ? '正在读取 Excel...' : message || '等待上传文件'}
        </div>
      </section>

      {missingItems.length > 0 && (
        <section className="warning-panel">
          <strong>缺失提示：</strong>
          所选日期没有匹配到 {missingItems.join('、')} 的数据，对应单元格已留空。
        </section>
      )}

      <section className="sheet-card">
        <div className="sheet-toolbar">
          <div className="tabs" role="tablist" aria-label="Sheet tabs">
            {SHEETS.map((sheet) => (
              <button
                aria-selected={sheet.key === activeSheetKey}
                className={sheet.key === activeSheetKey ? 'active' : ''}
                key={sheet.key}
                onClick={() => {
                  setActiveSheetKey(sheet.key)
                  setSelection(null)
                }}
                role="tab"
                type="button"
              >
                {sheet.title}
              </button>
            ))}
          </div>
          <div className="copy-actions">
            <button type="button" onClick={exportWorkbook}>
              导出 Excel
            </button>
            <button type="button" onClick={selectWholeSheet}>
              选择整张表
            </button>
            <button type="button" onClick={copySelection}>
              复制所选单元格
            </button>
          </div>
        </div>

        <div className="table-wrap">
          <table className="monitor-table">
            <tbody>
              {tableRows.map((row, rowIndex) => {
                let visibleColIndex = 0
                return (
                  <tr key={`${activeSheet.key}-${rowIndex}`}>
                    {row.cells.map((cell, cellIndex) => {
                      const currentCol = visibleColIndex
                      visibleColIndex += cell.colSpan ?? 1
                      return (
                        <td
                          className={[
                            cell.className,
                            isSelected(selection, rowIndex, currentCol) ? 'selected' : '',
                          ]
                            .filter(Boolean)
                            .join(' ')}
                          colSpan={cell.colSpan}
                          key={`${rowIndex}-${cellIndex}`}
                          onMouseDown={() => startSelection(rowIndex, currentCol)}
                          onMouseEnter={() => extendSelection(rowIndex, currentCol)}
                        >
                          {cell.value}
                        </td>
                      )
                    })}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      </section>
    </main>
  )
}

export default App
