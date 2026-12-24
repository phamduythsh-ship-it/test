
import React, { useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import { BarChart3, Bot, FileSpreadsheet, Send, Trash2, Upload } from 'lucide-react'

const norm = (value) => String(value ?? '')
  .normalize('NFD')
  .replace(/[\u0300-\u036f]/g, '')
  .replace(/đ/gi, 'd')
  .replace(/\u00a0/g, ' ')
  .replace(/[\r\n]+/g, ' ')
  .toLowerCase()
  .replace(/[^a-z0-9]+/g, ' ')
  .trim()

const clean = (value) => String(value ?? '')
  .replace(/\u00a0/g, ' ')
  .replace(/[\r\n]+/g, ' ')
  .trim()

const numberOf = (value) => {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  const s = clean(value).replace(/,/g, '')
  if (!s || !/^-?\d+(\.\d+)?$/.test(s)) return null
  const n = Number(s)
  return Number.isFinite(n) ? n : null
}

const fmt = (n) =>
  new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 2 }).format(n)

function dateFromValue(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getDate()}/${value.getMonth() + 1}/${value.getFullYear()}`
  }

  const s = clean(value)
  const m = s.match(/^(\d{1,2})[./-](\d{1,2})(?:[./-](\d{2,4}))?$/)

  if (m) {
    return `${Number(m[1])}/${Number(m[2])}/${m[3] ? (m[3].length === 2 ? `20${m[3]}` : m[3]) : ''}`.replace(/\/$/, '')
  }

  return ''
}

function dateFromSheet(name) {
  const m = String(name).match(/(\d{1,2})\s*(?:-|\s)\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)/i)
  if (!m) return ''

  const months = {
    jan:1,feb:2,mar:3,apr:4,may:5,jun:6,
    jul:7,aug:8,sep:9,oct:10,nov:11,dec:12
  }

  return `${Number(m[1])}/${months[m[2].toLowerCase()]}/2026`
}

function classifyTitle(grid, headerRow, startCol, endCol) {
  const words = ['inspection', 'repair log', 'request']

  for (let r = headerRow - 1; r >= Math.max(0, headerRow - 3); r--) {
    const line = grid[r] || []
    const nearby = line
      .slice(Math.max(0, startCol - 1), Math.min(line.length, endCol + 2))
      .map(norm)
      .join(' ')

    for (const word of words) {
      if (nearby.includes(word)) return word
    }
  }

  return ''
}

function mapMetric(header) {
  const h = norm(header)

  if (h.includes('department') || h === 'date') return 'department'
  if (h.includes('not completed')) return 'notCompleted'
  if (h.includes('completed')) return 'completed'
  if (h.includes('abnormal')) return 'abnormal'
  if (h.includes('ongoing')) return 'ongoing'
  if (h.includes('cancelled') || h.includes('canceled')) return 'cancelled'
  if (h.includes('location') || h.includes('problem')) return 'locationProblem'
  if (h === 'total' || h.startsWith('total ')) return 'total'

  return ''
}

function parseWorkbookTables(sheet) {
  const grid = sheet.grid || []
  const found = []

  for (let r = 0; r < grid.length; r++) {
    const row = grid[r] || []
    const cells = row.map(norm)

    const deptCol = cells.findIndex(v =>
      v === 'department' || v === 'date'
    )

    if (deptCol < 0 || deptCol > 2) continue

    const headers = []

    for (let c = deptCol; c < Math.min(row.length, deptCol + 8); c++) {
      headers.push({
        raw: clean(row[c]),
        key: mapMetric(row[c]),
        col: c
      })
    }

    if (
      !headers.some(h => h.key === 'total') ||
      !headers.some(h => h.key === 'completed')
    ) continue

    const title = classifyTitle(
      grid,
      r,
      deptCol,
      Math.min(row.length - 1, deptCol + 7)
    )

    const type = title.includes('repair')
      ? 'repair'
      : title.includes('request')
        ? 'request'
        : 'inspection'

    const isDateTable = cells[deptCol] === 'date'
    const records = []

    for (let rr = r + 1; rr < grid.length; rr++) {
      const dataRow = grid[rr] || []
      const first = clean(dataRow[deptCol])
      const key = norm(first)

      if (!first || key === 'department' || key === 'date') break

      const rec = {
        department: key === 'total' ? 'TOTAL' : first,
        sheet: sheet.name,
        type,
        row: rr + 1
      }

      for (const h of headers) {
        if (h.key && h.key !== 'department') {
          const n = numberOf(dataRow[h.col])
          rec[h.key] = n === null ? clean(dataRow[h.col]) : n
        }
      }

      if (isDateTable) {
        rec.date = dateFromValue(dataRow[deptCol])
      }

      records.push(rec)

      if (key === 'total') break
    }

    if (!records.length) continue

    let date = dateFromSheet(sheet.name)

    for (let up = Math.max(0, r - 3); up < r; up++) {
      for (
        let c = Math.max(0, deptCol - 1);
        c <= Math.min((grid[up] || []).length - 1, deptCol + 2);
        c++
      ) {
        const d = dateFromValue((grid[up] || [])[c])
        if (d) date = d
      }
    }

    const precedingText = grid
      .slice(Math.max(0, r - 5), r)
      .map(line => (line || []).map(clean).join(' '))
      .join(' ')

    const isSupplemental = norm(precedingText)
      .includes('thong ke khi chua chuyen checklist')

    found.push({
      sheet: sheet.name,
      type,
      date,
      row: r + 1,
      records,
      isDateTable,
      isSupplemental
    })
  }

  return found
}

function extractRequestedDates(input) {
  const matches = [...String(input || '').matchAll(
    /(?:ngay\s*)?(\d{1,2})\s*[./-]\s*(\d{1,2})(?:\s*[./-]\s*(\d{2,4}))?/gi
  )]

  const dates = matches.map(match => {
    const day = Number(match[1])
    const month = Number(match[2])
    const yearText = match[3] || ''
    const year = yearText
      ? Number(yearText.length === 2 ? `20${yearText}` : yearText)
      : null

    if (day < 1 || day > 31 || month < 1 || month > 12) return null
    return {
      day,
      month,
      year,
      value: `${day}/${month}${year !== null ? `/${year}` : ''}`
    }
  }).filter(Boolean)

  return dates.filter((date, index, all) =>
    all.findIndex(item =>
      item.day === date.day &&
      item.month === date.month &&
      item.year === date.year
    ) === index
  )
}

function findDepartmentRecords(tables, type, department, requestedDate) {
  const wanted = norm(department)
  const matches = []

  for (const table of tables) {
    if (table.type !== type || !dateMatches(table.date, requestedDate)) continue

    for (const record of table.records) {
      if (record.department !== 'TOTAL' && norm(record.department) === wanted) {
        matches.push(record)
      }
    }
  }

  return matches
}

function parseRequestedDate(input) {
  const text = String(input || '')

  const dateLike = text.match(
    /(?:ngay\s*)?(\d{1,2})\s*[./-]\s*(\d{0,2})(?:\s*[./-]\s*(\d{2,4}))?/i
  )

  if (!dateLike) {
    return { status: 'none', value: '' }
  }

  const day = Number(dateLike[1])
  const monthText = dateLike[2]
  const yearText = dateLike[3] || ''

  if (!monthText) {
    return {
      status: 'invalid',
      reason: 'Bạn nhập ngày chưa đầy đủ. Vui lòng nhập theo dạng ngày/tháng, ví dụ 31/10.'
    }
  }

  const month = Number(monthText)
  const year = yearText
    ? Number(yearText.length === 2 ? `20${yearText}` : yearText)
    : null

  if (month < 1 || month > 12 || day < 1 || day > 31) {
    return {
      status: 'invalid',
      reason: `Ngày ${dateLike[0]} không hợp lệ. Vui lòng kiểm tra lại ngày và tháng.`
    }
  }

  const daysInMonth = year !== null
    ? new Date(year, month, 0).getDate()
    : [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1]

  if (day > daysInMonth) {
    return {
      status: 'invalid',
      reason: `Ngày ${dateLike[0]} không tồn tại trong lịch. Vui lòng kiểm tra lại.`
    }
  }

  return {
    status: 'valid',
    value: `${day}/${month}${year !== null ? `/${year}` : ''}`
  }
}

function dateMatches(recordDate, requested) {
  if (!requested) return true

  const a = requested.match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{4}))?$/)
  if (!a) return false

  const d = String(recordDate || '').match(/(\d{1,2})\/(\d{1,2})(?:\/(\d{4}))?/)
  if (!d) return false

  const sameDayMonth =
    Number(d[1]) === Number(a[1]) &&
    Number(d[2]) === Number(a[2])

  if (!sameDayMonth) return false

  return !a[3] || (d[3] && Number(d[3]) === Number(a[3]))
}

function typeLabel(type) {
  return type === 'repair'
    ? 'Repair Log'
    : type === 'request'
      ? 'Request'
      : 'Inspection'
}

function findDepartmentRecord(table, department) {
  const wanted = norm(department)

  return table.records.find(r =>
    r.department !== 'TOTAL' &&
    norm(r.department) === wanted
  ) || null
}

function numericValue(record, key) {
  const n = numberOf(record?.[key])
  return n === null ? 0 : n
}

export default function App() {
  const [sheets, setSheets] = useState([])
  const [tables, setTables] = useState([])
  const [active, setActive] = useState(0)
  const [fileName, setFileName] = useState('')

  const [messages, setMessages] = useState([
    {
      role: 'assistant',
      text: 'Tải file Excel lên, sau đó hỏi tôi bất cứ câu hỏi nào về dữ liệu.'
    }
  ])

  const [question, setQuestion] = useState('')
  const inputRef = useRef(null)
  // Lưu ngữ cảnh gần nhất để hiểu các câu hỏi nối tiếp.
  const conversationContext = useRef({ department: '', date: '', type: '' })

  const rows = sheets[active]?.grid || []

  const columns = useMemo(() => {
    const max = Math.max(0, ...rows.map(r => r.length))
    return Array.from({ length: max }, (_, i) => XLSX.utils.encode_col(i))
  }, [rows])

  async function loadFile(file) {
    if (!file) return

    try {
      const buffer = await file.arrayBuffer()

      const workbook = XLSX.read(buffer, {
        type: 'array',
        cellDates: true
      })

      const loaded = workbook.SheetNames.map(name => ({
        name,
        grid: XLSX.utils.sheet_to_json(workbook.Sheets[name], {
          header: 1,
          defval: '',
          raw: true,
          blankrows: false
        })
      }))

      const parsed = loaded.flatMap(sheet =>
        parseWorkbookTables(sheet)
      )

      setFileName(file.name)
      setSheets(loaded)
      setTables(parsed)
      setActive(0)
      conversationContext.current = { department: '', date: '', type: '' }

      setMessages([{
        role: 'assistant',
        text: `Đã đọc **${file.name}** gồm ${loaded.length} sheet và nhận diện được **${parsed.length} bảng dữ liệu**.`
      }])
    } catch (error) {
      setMessages([{
        role: 'assistant',
        text: `Không đọc được file Excel: ${error.message}`
      }])
    }
  }

  function analyze(input, priorContext = {}) {
    if (!sheets.length) return 'Bạn hãy tải file Excel trước.'

    const q = norm(input)
    const parsedDate = parseRequestedDate(input)

    if (parsedDate.status === 'invalid') {
      return parsedDate.reason
    }

    const isFollowUp = /\b(vay|con|the|tiep|the nao|thi sao|con nua)\b/.test(q)
    const inheritedContext = isFollowUp ? priorContext : {}
    const requestedDate = parsedDate.value || inheritedContext.date || ''

    const deptNames = [
      'sizing',
      'weaving',
      'dyeing',
      'shower towel',
      'sewing',
      'set qc',
      'utility'
    ]

    const explicitDept = deptNames.find(d => q.includes(d))
    const dept = explicitDept || inheritedContext.department || ''

    const mentions = {
      inspection: /\binspection\b|kiem tra/.test(q),
      repair: /repair log|repair|sua chua|bao tri/.test(q),
      request: /\brequest\b|yeu cau|de nghi/.test(q)
    }

    const explicitTypes = Object.keys(mentions)
      .filter(k => mentions[k])
    const effectiveTypes = explicitTypes.length
      ? explicitTypes
      : inheritedContext.type ? [inheritedContext.type] : []

    const asksEachTable =
      /theo tung bang|tung bang|cac bang|nhieu bang/.test(q)

    const asksAllTypes =
      effectiveTypes.length >= 2 ||
      (asksEachTable && !!dept)

    const requestedTypes = asksAllTypes
      ? (effectiveTypes.length
          ? effectiveTypes
          : ['inspection', 'repair', 'request'])
      : effectiveTypes.length === 1
        ? effectiveTypes
        : ['inspection']

    const metric =
      /not completed|chua hoan thanh|chua xong|chua kiem tra|chua thuc hien|con lai/.test(q)
        ? 'notCompleted'
        : /abnormal|bat thuong/.test(q)
          ? 'abnormal'
          : /ongoing|dang xu ly|dang thuc hien/.test(q)
            ? 'ongoing'
            : /cancelled|canceled|da huy/.test(q)
              ? 'cancelled'
              : /completed|hoan thanh|da xong/.test(q)
                ? 'completed'
                : /tong|total|bao nhieu|so luong|may/.test(q)
                  ? 'total'
                  : ''

    const metricLabels = {
      total: 'Tổng số',
      completed: 'Đã hoàn thành',
      notCompleted: 'Chưa hoàn thành',
      abnormal: 'Bất thường',
      ongoing: 'Đang xử lý',
      cancelled: 'Đã hủy'
    }

    // So sánh dữ liệu của cùng một xưởng giữa hai ngày được hỏi.
    // Nhánh này phải chạy trước bộ lọc ngày đơn và không so sánh các xưởng khác.
    const comparisonDates = extractRequestedDates(input)
    const isComparison = /so sanh|doi chieu|chenh lech/.test(q)

    if (isComparison && comparisonDates.length >= 2) {
      if (!dept) {
        return 'Bạn muốn so sánh dữ liệu của xưởng nào? Ví dụ: so sánh Repair Log của SIZING ngày 1/11 và 2/11.'
      }

      const comparisonType = effectiveTypes.length === 1
        ? effectiveTypes[0]
        : explicitTypes.includes('repair')
          ? 'repair'
          : explicitTypes.includes('request')
            ? 'request'
            : 'inspection'

      const firstDate = comparisonDates[0]
      const secondDate = comparisonDates[1]
      const firstRecords = findDepartmentRecords(
        tables, comparisonType, dept, firstDate.value
      )
      const secondRecords = findDepartmentRecords(
        tables, comparisonType, dept, secondDate.value
      )

      if (!firstRecords.length || !secondRecords.length) {
        const missing = []
        if (!firstRecords.length) missing.push(firstDate.value)
        if (!secondRecords.length) missing.push(secondDate.value)
        return `Không tìm thấy dữ liệu ${typeLabel(comparisonType)} của xưởng ${dept.toUpperCase()} vào ngày ${missing.join(' và ')}. Tôi chỉ đối chiếu đúng xưởng ${dept.toUpperCase()}, không lấy số liệu của xưởng khác.`
      }

      const sumRecords = (records, key) => records.reduce(
        (sum, record) => sum + numericValue(record, key), 0
      )

      const comparisonMetrics = [
        ['total', 'Tổng số'],
        ['completed', 'Đã hoàn thành'],
        ['notCompleted', 'Chưa hoàn thành'],
        ['abnormal', 'Bất thường'],
        ['ongoing', 'Đang xử lý'],
        ['cancelled', 'Đã hủy']
      ].filter(([key]) =>
        firstRecords.some(record => record[key] !== undefined && record[key] !== '') ||
        secondRecords.some(record => record[key] !== undefined && record[key] !== '')
      )

      const comparisonRows = comparisonMetrics.map(([key, label]) => {
        const firstValue = sumRecords(firstRecords, key)
        const secondValue = sumRecords(secondRecords, key)
        return {
          'Chỉ tiêu': label,
          [firstDate.value]: fmt(firstValue),
          [secondDate.value]: fmt(secondValue),
          'Chênh lệch': fmt(secondValue - firstValue)
        }
      })

      return {
        table: true,
        title: `So sánh ${typeLabel(comparisonType)} của xưởng ${dept.toUpperCase()} ngày ${firstDate.value} và ${secondDate.value}. Chênh lệch = ngày sau − ngày trước.`,
        headers: ['Chỉ tiêu', firstDate.value, secondDate.value, 'Chênh lệch'],
        records: comparisonRows
      }
    }

    // Nhánh so sánh hai ngày đã được xử lý phía trên.

    const isRanking =
      /xep hang|nhieu nhat|cao nhat|lon nhat|it nhat|thap nhat|dung dau|top/.test(q)

    const explicitTable =
      /dua bang|hien thi bang|cho bang|xem bang|du lieu bang|theo tung xuong|theo tung bang|liet ke|danh sach/.test(q)

    const asksDetail =
      explicitTable ||
      /du lieu|chi tiet|hien thi|cho xem|xem tat ca|tat ca xuong/.test(q)

    const asksSummary =
      !explicitTable &&
      /tong so|tong cong|tong quan|ty le|phan tram|tom tat|nhan xet|danh gia|tinh hinh/.test(q)

    const asksAllDates =
      /tat ca ngay|toan bo ngay|cac ngay|theo ngay|lich su/.test(q)

    if (!requestedDate && !asksAllDates) {
      const availableDates = [...new Set(
        tables
          .filter(t => requestedTypes.includes(t.type) && t.date)
          .map(t => t.date)
      )]

      if (availableDates.length > 1) {
        return `Bạn muốn xem ngày nào? File hiện có dữ liệu ${typeLabel(requestedTypes[0])} ở các ngày: ${availableDates.slice(0, 12).join(', ')}${availableDates.length > 12 ? ', ...' : ''}.`
      }
    }

    let relevant = tables.filter(t =>
      requestedTypes.includes(t.type) &&
      dateMatches(t.date, requestedDate)
    )

    if (/tuan|weekly|week/.test(q)) {
      relevant = relevant.filter(t =>
        /week|\d+\s*-\s*\d+/.test(norm(t.sheet))
      )
    } else {
      relevant = relevant.filter(t =>
        !/week|\d+\s*-\s*\d+/.test(norm(t.sheet))
      )
    }

    if (!/checklist|chua chuyen/.test(q)) {
      relevant = relevant.filter(t => !t.isSupplemental)
    }

    if (!relevant.length) {
      const wanted = requestedTypes.map(typeLabel).join(', ')

      return `Không tìm thấy bảng ${wanted} ${requestedDate ? `ngày ${requestedDate}` : ''} trong workbook. Các sheet có dữ liệu: ${sheets.map(s => s.name).join(', ')}.`
    }

    const fmtDate = relevant[0].date || relevant[0].sheet

    // Tổng hợp một xưởng qua nhiều bảng.
    if (asksAllTypes && dept) {
      const byType = requestedTypes.map(type => {
        const table = relevant.find(t => t.type === type)
        const record = table
          ? findDepartmentRecord(table, dept)
          : null

        return {
          type,
          total: numericValue(record, 'total'),
          completed: numericValue(record, 'completed'),
          notCompleted: numericValue(record, 'notCompleted'),
          abnormal: numericValue(record, 'abnormal'),
          ongoing: numericValue(record, 'ongoing'),
          cancelled: numericValue(record, 'cancelled')
        }
      })

      const sum = key =>
        byType.reduce((acc, item) => acc + item[key], 0)

      const resultRows = byType.map(item => ({
        'Bảng': typeLabel(item.type),
        'Xưởng': dept.toUpperCase(),
        'Tổng': item.total,
        'Hoàn thành': item.completed,
        'Chưa hoàn thành': item.notCompleted,
        'Bất thường': item.abnormal,
        'Đang xử lý': item.ongoing,
        'Đã hủy': item.cancelled
      }))

      resultRows.push({
        'Bảng': 'TỔNG CỘNG',
        'Xưởng': dept.toUpperCase(),
        'Tổng': sum('total'),
        'Hoàn thành': sum('completed'),
        'Chưa hoàn thành': sum('notCompleted'),
        'Bất thường': sum('abnormal'),
        'Đang xử lý': sum('ongoing'),
        'Đã hủy': sum('cancelled')
      })

      return {
        table: true,
        title: `Tổng hợp xưởng ${dept.toUpperCase()} ngày ${fmtDate} qua các bảng Inspection, Repair Log và Request.`,
        headers: [
          'Bảng',
          'Xưởng',
          'Tổng',
          'Hoàn thành',
          'Chưa hoàn thành',
          'Bất thường',
          'Đang xử lý',
          'Đã hủy'
        ],
        records: resultRows
      }
    }

    // Tổng hợp toàn nhà máy qua nhiều bảng.
    if (asksAllTypes) {
      const resultRows = requestedTypes.map(type => {
        const table = relevant.find(t => t.type === type)
        const total = table?.records.find(r =>
          r.department === 'TOTAL'
        )

        return {
          'Bảng': typeLabel(type),
          'Tổng': numericValue(total, 'total'),
          'Hoàn thành': numericValue(total, 'completed'),
          'Chưa hoàn thành': numericValue(total, 'notCompleted'),
          'Bất thường': numericValue(total, 'abnormal'),
          'Đang xử lý': numericValue(total, 'ongoing'),
          'Đã hủy': numericValue(total, 'cancelled')
        }
      })

      return {
        table: true,
        title: `Tổng hợp các bảng báo cáo ngày ${fmtDate}.`,
        headers: [
          'Bảng',
          'Tổng',
          'Hoàn thành',
          'Chưa hoàn thành',
          'Bất thường',
          'Đang xử lý',
          'Đã hủy'
        ],
        records: resultRows
      }
    }

    const selected =
      relevant.find(t => t.type === requestedTypes[0]) || relevant[0]

    const type = selected.type
    const typeName = typeLabel(type)

    let records = selected.records.filter(r =>
      r.department !== 'TOTAL'
    )

    if (dept) {
      records = records.filter(r =>
        norm(r.department) === norm(dept)
      )
    }

    const chosenMetric = metric ||
      (type === 'inspection' ? 'notCompleted' : 'ongoing')

    const totalRow = selected.records.find(r =>
      r.department === 'TOTAL'
    )

    // So sánh xưởng: trả lời bằng câu văn phân tích.
    if (isComparison) {
      const validRecords = selected.records.filter(r =>
        r.department !== 'TOTAL'
      )

      if (validRecords.length < 2) {
        return `Không đủ dữ liệu của ít nhất hai xưởng để so sánh trong báo cáo ${typeName} ngày ${fmtDate}.`
      }

      const compareMetric = metric || 'total'

      const sorted = [...validRecords].sort((a, b) =>
        numericValue(b, compareMetric) -
        numericValue(a, compareMetric)
      )

      const highest = sorted[0]
      const lowest = sorted[sorted.length - 1]

      const highValue = numericValue(highest, compareMetric)
      const lowValue = numericValue(lowest, compareMetric)
      const difference = highValue - lowValue

      const metricName = metricLabels[compareMetric] || 'Tổng số'

      const rankingText = sorted.map((r, i) =>
        `${i + 1}. ${r.department}: ${fmt(numericValue(r, compareMetric))}`
      ).join('; ')

      return `So sánh các xưởng trong báo cáo **${typeName} ngày ${fmtDate}**, theo chỉ tiêu **${metricName}**:\n\nXưởng **${highest.department}** cao nhất với **${fmt(highValue)}**; xưởng **${lowest.department}** thấp nhất với **${fmt(lowValue)}**. Chênh lệch giữa hai xưởng là **${fmt(difference)}**.\n\nThứ tự các xưởng: ${rankingText}.`
    }

    // Xếp hạng: trả về bảng.
    if (isRanking) {
      const sorted = [...selected.records.filter(r =>
        r.department !== 'TOTAL'
      )].sort((a, b) =>
        numericValue(b, chosenMetric) -
        numericValue(a, chosenMetric)
      )

      return {
        table: true,
        title: `Xếp hạng ${metricLabels[chosenMetric] || 'số liệu'} theo xưởng – ${typeName}, ngày ${fmtDate}.`,
        headers: [
          'Hạng',
          'Xưởng',
          'Tổng',
          'Hoàn thành',
          'Chưa hoàn thành',
          'Bất thường'
        ],
        records: sorted.map((r, i) => ({
          'Hạng': i + 1,
          'Xưởng': r.department,
          'Tổng': r.total ?? 0,
          'Hoàn thành': r.completed ?? 0,
          'Chưa hoàn thành': r.notCompleted ?? 0,
          'Bất thường': r.abnormal ?? 0
        }))
      }
    }

    // Yêu cầu xem dữ liệu: luôn trả bảng.
    if (asksDetail && !asksSummary) {
      return {
        table: true,
        title: `Dữ liệu ${typeName} ngày ${fmtDate}${dept ? ` – ${dept.toUpperCase()}` : ' theo từng xưởng'}.`,
        headers: [
          'Xưởng',
          'Tổng',
          'Hoàn thành',
          'Chưa hoàn thành',
          'Bất thường',
          'Đang xử lý',
          'Đã hủy'
        ],
        records: records.map(r => ({
          'Xưởng': r.department,
          'Tổng': r.total ?? '',
          'Hoàn thành': r.completed ?? '',
          'Chưa hoàn thành': r.notCompleted ?? '',
          'Bất thường': r.abnormal ?? '',
          'Đang xử lý': r.ongoing ?? '',
          'Đã hủy': r.cancelled ?? ''
        }))
      }
    }

    // Hỏi số liệu một xưởng: trả lời bằng câu văn.
    if (dept) {
      const r = records[0]

      if (!r) {
        return `Không tìm thấy xưởng ${dept.toUpperCase()} trong bảng ${typeName} ngày ${fmtDate}.`
      }

      const total = numericValue(r, 'total')
      const completed = numericValue(r, 'completed')
      const rate = total > 0 ? completed / total * 100 : 0

      return `Ngày **${fmtDate}**, xưởng **${r.department}** trong báo cáo **${typeName}** có tổng cộng **${fmt(total)}**; hoàn thành **${fmt(completed)}**; chưa hoàn thành **${fmt(numericValue(r, 'notCompleted'))}**; bất thường **${fmt(numericValue(r, 'abnormal'))}**; tỷ lệ hoàn thành **${fmt(rate)}%**.`
    }

    // Hỏi tổng quan toàn nhà máy: trả lời bằng câu văn.
    if (totalRow) {
      const total = numericValue(totalRow, 'total')
      const completed = numericValue(totalRow, 'completed')
      const rate = total > 0 ? completed / total * 100 : 0

      return `Trong báo cáo **${typeName} ngày ${fmtDate}**, toàn nhà máy có tổng cộng **${fmt(total)}**; hoàn thành **${fmt(completed)}**; chưa hoàn thành **${fmt(numericValue(totalRow, 'notCompleted'))}**; bất thường **${fmt(numericValue(totalRow, 'abnormal'))}**; tỷ lệ hoàn thành **${fmt(rate)}%**. Nguồn: sheet **${selected.sheet}**, dòng tổng ${totalRow.row}.`
    }

    return `Không tìm thấy dòng tổng hợp trong bảng ${typeName} ngày ${fmtDate}.`
  }

  function send() {
    const text = question.trim()
    if (!text) return

    const previousContext = conversationContext.current
    const result = analyze(text, previousContext)

    const normalizedQuestion = norm(text)
    const explicitDepartment = ['sizing', 'weaving', 'dyeing', 'shower towel', 'sewing', 'set qc', 'utility']
      .find(name => normalizedQuestion.includes(name))
    const explicitDate = parseRequestedDate(text)
    const explicitType = /repair log|repair|sua chua|bao tri/.test(normalizedQuestion)
      ? 'repair'
      : /\brequest\b|yeu cau|de nghi/.test(normalizedQuestion)
        ? 'request'
        : /\binspection\b|kiem tra/.test(normalizedQuestion)
          ? 'inspection'
          : ''
    const isFollowUp = /\b(vay|con|the|tiep|the nao|thi sao|con nua)\b/.test(normalizedQuestion)
    const canKeepContext = isFollowUp
    conversationContext.current = {
      department: explicitDepartment || (canKeepContext ? previousContext.department : ''),
      date: (explicitDate.status === 'valid' ? explicitDate.value : '') || (canKeepContext ? previousContext.date : ''),
      type: explicitType || (canKeepContext ? previousContext.type : '')
    }

    setMessages(m => [
      ...m,
      { role: 'user', text },
      typeof result === 'string'
        ? { role: 'assistant', text: result }
        : {
            role: 'assistant',
            table: true,
            title: result.title,
            headers: result.headers,
            records: result.records
          }
    ])

    setQuestion('')
  }

  return (
    <main className="app">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-icon"><BarChart3 size={22} /></div>
          <span>MM-AI</span>
        </div>

        <button
          className="upload-btn"
          onClick={() => inputRef.current?.click()}
        >
          <Upload size={18} /> Tải file Excel
        </button>

        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          hidden
          onChange={e => loadFile(e.target.files[0])}
        />

        {fileName && (
          <div className="file-card">
            <FileSpreadsheet size={20} />
            <div>
              <b>{fileName}</b>
              <small>{sheets.length} sheet • {tables.length} bảng nhận diện</small>
            </div>
          </div>
        )}

        <div className="sheets">
          {sheets.map((s, i) => (
            <button
              key={s.name}
              className={i === active ? 'sheet active' : 'sheet'}
              onClick={() => setActive(i)}
            >
              {s.name}
            </button>
          ))}
        </div>

        <button
          className="clear"
          onClick={() => {
            setSheets([])
            setTables([])
            setFileName('')
            conversationContext.current = { department: '', date: '', type: '' }
            setMessages([{
              role: 'assistant',
              text: 'Tải file Excel lên để bắt đầu.'
            }])
          }}
        >
          <Trash2 size={16} /> Xóa dữ liệu
        </button>
      </aside>

      <section className="chat">
        <header>
          <div>
            <Bot size={20} />
            <b>Trợ lý phân tích dữ liệu</b>
          </div>
          <span>{sheets[active]?.name || 'Chưa có sheet'}</span>
        </header>

        <div className="messages">
          {messages.map((m, i) => (
            <div key={i} className={`message ${m.role}`}>
              <div className="avatar">
                {m.role === 'assistant' ? <Bot size={17} /> : 'Bạn'}
              </div>

              <div className="bubble">
                {m.table ? (
                  <>
                    <p><strong>{m.title}</strong></p>

                    <div className="result-table-wrap">
                      <table className="result-table">
                        <thead>
                          <tr>
                            {m.headers.map(h => (
                              <th key={h}>{h}</th>
                            ))}
                          </tr>
                        </thead>

                        <tbody>
                          {m.records.map((record, j) => (
                            <tr key={j}>
                              {m.headers.map(h => (
                                <td key={h}>{record[h] ?? ''}</td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                ) : (
                  m.text.split('\n').map((line, j) => (
                    <p
                      key={j}
                      dangerouslySetInnerHTML={{
                        __html: line.replace(
                          /\*\*(.*?)\*\*/g,
                          '<strong>$1</strong>'
                        )
                      }}
                    />
                  ))
                )}
              </div>
            </div>
          ))}
        </div>

        <div className="composer">
          <input
            value={question}
            onChange={e => setQuestion(e.target.value)}
            onKeyDown={e => e.key === 'Enter' && send()}
            placeholder="Ví dụ: So sánh các xưởng ngày 21/9/2026"
          />

          <button onClick={send} aria-label="Gửi">
            <Send size={19} />
          </button>
        </div>
      </section>

      {rows.length > 0 && (
        <aside className="preview">
          <h3>Xem dữ liệu</h3>

          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  {columns.slice(0, 8).map(c => (
                    <th key={c}>{c}</th>
                  ))}
                </tr>
              </thead>

              <tbody>
                {rows.slice(0, 30).map((r, i) => (
                  <tr key={i}>
                    {columns.slice(0, 8).map((c, j) => (
                      <td key={c}>{clean(r[j])}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </aside>
      )}
    </main>
  )
}
