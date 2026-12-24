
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

/**
 * Trích xuất tất cả ngày được hỏi.
 * Ví dụ:
 * "ngày 1/11 và 2/11" -> ["1/11", "2/11"]
 * "ngày 1/11/2026 và 2/11/2026" -> đủ cả năm.
 */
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

function parseRequestedDate(input) {
  const text = String(input || '')

  const dateLike = text.match(
    /(?:ngay\s*)?(\d{1,2})\s*[./-]\s*(\d{1,2})(?:\s*[./-]\s*(\d{2,4}))?/i
  )

  if (!dateLike) {
    return { status: 'none', value: '' }
  }

  const day = Number(dateLike[1])
  const month = Number(dateLike[2])
  const yearText = dateLike[3] || ''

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

/**
 * Lấy tất cả dòng dữ liệu của đúng xưởng, đúng loại báo cáo,
 * đúng ngày. Không lấy dữ liệu của xưởng khác.
 */
function findDepartmentRecords(tables, type, department, requestedDate) {
  const wanted = norm(department)
  const matches = []

  for (const table of tables) {
    if (
      table.type !== type ||
      !dateMatches(table.date, requestedDate)
    ) continue

    for (const record of table.records) {
      if (
        record.department !== 'TOTAL' &&
        norm(record.department) === wanted
      ) {
        matches.push(record)
      }
    }
  }

  return matches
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

  function analyze(input) {
    if (!sheets.length) return 'Bạn hãy tải file Excel trước.'

    const q = norm(input)
    const parsedDate = parseRequestedDate(input)

    if (parsedDate.status === 'invalid') {
      return parsedDate.reason
    }

    const requestedDate = parsedDate.value

    const deptNames = [
      'sizing',
      'weaving',
      'dyeing',
      'shower towel',
      'sewing',
      'set qc',
      'utility'
    ]

    const dept = deptNames.find(d => q.includes(d))

    const mentions = {
      inspection: /\binspection\b|kiem tra/.test(q),
      repair: /repair log|repair|sua chua|bao tri/.test(q),
      request: /\brequest\b|yeu cau|de nghi/.test(q)
    }

    const explicitTypes = Object.keys(mentions)
      .filter(k => mentions[k])

    const asksEachTable =
      /theo tung bang|tung bang|cac bang|nhieu bang/.test(q)

    const asksAllTypes =
      explicitTypes.length >= 2 ||
      (asksEachTable && !!dept)

    const requestedTypes = asksAllTypes
      ? (explicitTypes.length
          ? explicitTypes
          : ['inspection', 'repair', 'request'])
      : explicitTypes.length === 1
        ? explicitTypes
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

    // Nhận diện yêu cầu so sánh.
    const isComparison =
      /so sanh|doi chieu|chenh lech/.test(q)

    // Xử lý so sánh hai ngày trước khi lọc dữ liệu theo một ngày.
    if (isComparison) {
      const comparisonDates = extractRequestedDates(input)

      if (comparisonDates.length >= 2) {
        if (!dept) {
          return 'Bạn muốn so sánh dữ liệu của xưởng nào? Ví dụ: so sánh Repair Log của SIZING ngày 1/11 và 2/11.'
        }

        const comparisonType = explicitTypes.length === 1
          ? explicitTypes[0]
          : explicitTypes.includes('repair')
            ? 'repair'
            : explicitTypes.includes('request')
              ? 'request'
              : 'inspection'

        const firstDate = comparisonDates[0]
        const secondDate = comparisonDates[1]

        const firstRecords = findDepartmentRecords(
          tables,
          comparisonType,
          dept,
          firstDate.value
        )

        const secondRecords = findDepartmentRecords(
          tables,
          comparisonType,
          dept,
          secondDate.value
        )

        if (!firstRecords.length || !secondRecords.length) {
          const missing = []

          if (!firstRecords.length) missing.push(firstDate.value)
          if (!secondRecords.length) missing.push(secondDate.value)

          return `Không tìm thấy dữ liệu ${typeLabel(comparisonType)} của xưởng ${dept.toUpperCase()} vào ngày ${missing.join(' và ')}. Tôi chỉ đối chiếu đúng xưởng ${dept.toUpperCase()}, không lấy số liệu của xưởng khác.`
        }

        const sumRecords = (records, key) => records.reduce(
          (sum, record) => sum + numericValue(record, key),
          0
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
          headers: [
            'Chỉ tiêu',
            firstDate.value,
            secondDate.value,
            'Chênh lệch'
          ],
          records: comparisonRows
        }
      }
    }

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
        const matchingTables = relevant.filter(t => t.type === type)

        const records = matchingTables
          .flatMap(table => table.records)
          .filter(record =>
            record.department !== 'TOTAL' &&
            norm(record.department) === norm(dept)
          )

        const sum = key => records.reduce(
          (acc, record) => acc + numericValue(record, key),
          0
        )

        return {
          type,
          total: sum('total'),
          completed: sum('completed'),
          notCompleted: sum('notCompleted'),
          abnormal: sum('abnormal'),
          ongoing: sum('ongoing'),
          cancelled: sum('cancelled')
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
        const matchingTables = relevant.filter(t => t.type === type)

        const totalRows = matchingTables
          .flatMap(table => table.records)
          .filter(record => record.department === 'TOTAL')

        const sum = key => totalRows.reduce(
          (acc, record) => acc + numericValue(record, key),
          0
        )

        return {
          'Bảng': typeLabel(type),
          'Tổng': sum('total'),
          'Hoàn thành': sum('completed'),
          'Chưa hoàn thành': sum('notCompleted'),
          'Bất thường': sum('abnormal'),
          'Đang xử lý': sum('ongoing'),
          'Đã hủy': sum('cancelled')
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

    // So sánh các xưởng trong cùng một ngày.
    // Không dùng nhánh này khi câu hỏi đã có hai ngày.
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

    const result = analyze(text)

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
