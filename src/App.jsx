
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

function classifyTitle(grid, headerRow, startCol, endCol, sheetName) {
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
    const deptCol = cells.findIndex(v => v === 'department' || v === 'date')

    if (deptCol < 0) continue

    const endCol = Math.min(row.length - 1, deptCol + 8)

    const headers = row.slice(deptCol, endCol + 1).map((v, i) => ({
      raw: clean(v),
      key: mapMetric(v),
      col: deptCol + i
    }))

    const hasTotal = headers.some(h => h.key === 'total')
    const hasCompleted = headers.some(h => h.key === 'completed')
    const isDateTable = cells[deptCol] === 'date'

    if (!hasTotal || !hasCompleted) continue

    const title = classifyTitle(grid, r, deptCol, endCol, sheet.name)

    const type = title.includes('repair')
      ? 'repair'
      : title.includes('request')
        ? 'request'
        : 'inspection'

    if (deptCol > 2) continue

    const records = []

    for (let rr = r + 1; rr < grid.length; rr++) {
      const dataRow = grid[rr] || []
      const first = clean(dataRow[deptCol])

      if (!first) break

      const key = norm(first)

      if (['department', 'date'].includes(key)) break

      if (key.startsWith('total')) {
        const rec = {
          department: 'TOTAL',
          sheet: sheet.name,
          type,
          row: rr + 1
        }

        headers.forEach(h => {
          if (h.key && h.key !== 'department') {
            rec[h.key] = numberOf(dataRow[h.col]) ?? clean(dataRow[h.col])
          }
        })

        records.push(rec)
        break
      }

      const rec = {
        department: first,
        sheet: sheet.name,
        type,
        row: rr + 1
      }

      headers.forEach(h => {
        if (h.key && h.key !== 'department') {
          rec[h.key] = numberOf(dataRow[h.col]) ?? clean(dataRow[h.col])
        }
      })

      if (isDateTable) {
        rec.date = dateFromValue(dataRow[deptCol])
      }

      records.push(rec)
    }

    if (!records.length) continue

    let date = dateFromSheet(sheet.name)

    for (let up = Math.max(0, r - 3); up < r; up++) {
      for (
        let c = Math.max(0, deptCol - 1);
        c <= Math.min((grid[up] || []).length - 1, deptCol + 1);
        c++
      ) {
        const d = dateFromValue((grid[up] || [])[c])
        if (d) date = d
      }
    }

    found.push({
      sheet: sheet.name,
      type,
      date,
      row: r + 1,
      records,
      isDateTable
    })
  }

  return found
}

function dateMatches(recordDate, requested) {
  if (!requested) return true

  const a = requested.match(/(\d{1,2})[./-](\d{1,2})/)
  if (!a) return true

  const d = String(recordDate || '').match(/(\d{1,2})\/(\d{1,2})/)

  return !!d &&
    Number(d[1]) === Number(a[1]) &&
    Number(d[2]) === Number(a[2])
}

function getQuestionIntent(q) {
  const summaryWords = [
    'tong so', 'tong cong', 'tong quan', 'tong ket',
    'ty le', 'phan tram', 'bao cao tong hop',
    'tom tat', 'nhan xet', 'danh gia',
    'tinh hinh', 'ket luan', 'overall', 'summary'
  ]

  const detailWords = [
    'du lieu', 'chi tiet', 'danh sach',
    'liet ke', 'hien thi', 'cho xem',
    'xem', 'bang', 'cac may', 'nhung may',
    'ten may', 'dong du lieu', 'theo tung',
    'thong tin tung', 'tat ca cac may',
    'toan bo danh sach'
  ]

  const rankingWords = [
    'xep hang', 'nhieu nhat', 'cao nhat',
    'lon nhat', 'it nhat', 'thap nhat',
    'so sanh', 'dung dau', 'top'
  ]

  if (rankingWords.some(w => q.includes(w))) return 'ranking'
  if (summaryWords.some(w => q.includes(w))) return 'summary'
  if (detailWords.some(w => q.includes(w))) return 'detail'

  // Các câu hỏi về một con số cụ thể thường cần câu trả lời ngắn.
  if (
    /bao nhieu/.test(q) &&
    !/bao nhieu may nao|bao nhieu may co ten|danh sach.*bao nhieu/.test(q)
  ) {
    return 'summary'
  }

  // Mặc định câu hỏi truy xuất dữ liệu sẽ trả về bảng.
  return 'detail'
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

      const parsed = loaded.flatMap(sheet => parseWorkbookTables(sheet))

      setFileName(file.name)
      setSheets(loaded)
      setTables(parsed)
      setActive(0)

      setMessages([{
        role: 'assistant',
        text: `Đã đọc **${file.name}** gồm ${loaded.length} sheet và nhận diện được **${parsed.length} bảng dữ liệu có cấu trúc**.`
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

    const requestedDate =
      input.match(/(?:ngay\s*)?(\d{1,2}[./-]\d{1,2}(?:[./-]\d{2,4})?)/i)?.[1] || ''

    const wantsRepair = /repair|sua chua|bao tri/.test(q)
    const wantsRequest = /request|yeu cau|de nghi/.test(q)

    const type = wantsRepair
      ? 'repair'
      : wantsRequest
        ? 'request'
        : 'inspection'

    const typeLabel = type === 'repair'
      ? 'Repair Log'
      : type === 'request'
        ? 'Request'
        : 'Inspection'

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
                : /tong|total|so luong|may/.test(q)
                  ? 'total'
                  : ''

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
    const intent = getQuestionIntent(q)

    const isRanking = intent === 'ranking'

    let relevant = tables.filter(t =>
      t.type === type && dateMatches(t.date, requestedDate)
    )

    if (requestedDate && !relevant.length) {
      return `Không tìm thấy bảng **${typeLabel}** cho ngày ${requestedDate} trong workbook.`
    }

    if (!relevant.length) {
      return `Tôi đã đọc ${sheets.length} sheet nhưng chưa nhận diện được bảng ${typeLabel} phù hợp với câu hỏi này.`
    }

    if (/tuan|weekly|week/.test(q)) {
      relevant = relevant.filter(t =>
        /week|\d+\s*-\s*\d+/.test(norm(t.sheet))
      )
    } else {
      relevant = relevant.filter(t =>
        !/week|\d+\s*-\s*\d+/.test(norm(t.sheet))
      )
    }

    if (!relevant.length) {
      return `Không tìm thấy bảng ${typeLabel} đúng khoảng thời gian được hỏi.`
    }

    const selected = relevant[relevant.length - 1]

    let records = selected.records.filter(r => r.department !== 'TOTAL')

    if (dept) {
      records = records.filter(r =>
        norm(r.department).includes(dept)
      )
    }

    const chosenMetric = metric ||
      (type === 'inspection' ? 'notCompleted' : 'ongoing')

    const metricLabels = {
      total: 'Tổng số',
      completed: 'Đã hoàn thành',
      notCompleted: 'Chưa hoàn thành',
      abnormal: 'Bất thường',
      ongoing: 'Đang xử lý',
      cancelled: 'Đã hủy'
    }

    const totalRow = selected.records.find(r =>
      r.department === 'TOTAL'
    )

    const fmtDate = selected.date || selected.sheet

    // Trường hợp yêu cầu xem danh sách hoặc dữ liệu chi tiết.
    if (intent === 'detail') {
      if (!records.length) {
        return `Không tìm thấy dữ liệu chi tiết phù hợp trong báo cáo ${typeLabel} ngày ${fmtDate}.`
      }

      return {
        table: true,
        title: `Dữ liệu ${typeLabel} ngày ${fmtDate}${dept ? ` – ${dept.toUpperCase()}` : ' theo từng xưởng'}.`,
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

    // Trường hợp xếp hạng hoặc so sánh.
    if (isRanking || (!dept && /xưởng|xuong|department/.test(q))) {
      const sorted = [...records].sort((a, b) =>
        (Number(b[chosenMetric]) || 0) -
        (Number(a[chosenMetric]) || 0)
      )

      if (!sorted.length) {
        return `Không có dữ liệu xưởng trong bảng ${typeLabel} ngày ${fmtDate}.`
      }

      return {
        table: true,
        title: `Xếp hạng ${metricLabels[chosenMetric] || 'số liệu'} theo xưởng – ${typeLabel}, ngày ${fmtDate}.`,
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
          'Tổng': r.total ?? '',
          'Hoàn thành': r.completed ?? '',
          'Chưa hoàn thành': r.notCompleted ?? '',
          'Bất thường': r.abnormal ?? ''
        }))
      }
    }

    // Trường hợp hỏi tổng số, tỷ lệ hoặc nhận xét.
    if (intent === 'summary') {
      if (dept) {
        const r = records[0]

        if (!r) {
          return `Không tìm thấy xưởng ${dept.toUpperCase()} trong báo cáo ${typeLabel} ngày ${fmtDate}.`
        }

        const completed = Number(r.completed) || 0
        const total = Number(r.total) || 0
        const rate = total > 0 ? completed / total * 100 : 0

        return `Ngày **${fmtDate}**, xưởng **${r.department}** có tổng cộng **${fmt(r.total || 0)}**. Đã hoàn thành: **${fmt(completed)}**; chưa hoàn thành: **${fmt(r.notCompleted || 0)}**; bất thường: **${fmt(r.abnormal || 0)}**. Tỷ lệ hoàn thành: **${fmt(rate)}%**.`
      }

      if (totalRow) {
        const total = Number(totalRow.total) || 0
        const completed = Number(totalRow.completed) || 0
        const rate = total > 0 ? completed / total * 100 : 0

        return `Trong báo cáo **${typeLabel} ngày ${fmtDate}**, toàn nhà máy có tổng cộng **${fmt(total)}**. Đã hoàn thành: **${fmt(completed)}**; chưa hoàn thành: **${fmt(totalRow.notCompleted || 0)}**; bất thường: **${fmt(totalRow.abnormal || 0)}**. Tỷ lệ hoàn thành: **${fmt(rate)}%**. Nguồn: sheet **${selected.sheet}**.`
      }

      return `Tôi chưa tìm thấy dòng tổng hợp toàn nhà máy trong báo cáo ${typeLabel} ngày ${fmtDate}.`
    }

    // Mặc định không tự bịa số liệu nếu không tìm thấy nguồn.
    return {
      table: true,
      title: `Dữ liệu ${typeLabel} ngày ${fmtDate}.`,
      headers: [
        'Xưởng',
        'Tổng',
        'Hoàn thành',
        'Chưa hoàn thành',
        'Bất thường'
      ],
      records: records.map(r => ({
        'Xưởng': r.department,
        'Tổng': r.total ?? '',
        'Hoàn thành': r.completed ?? '',
        'Chưa hoàn thành': r.notCompleted ?? '',
        'Bất thường': r.abnormal ?? ''
      }))
    }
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

        <button className="upload-btn" onClick={() => inputRef.current?.click()}>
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
          <div><Bot size={20} /><b>Trợ lý phân tích dữ liệu</b></div>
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
                            {m.headers.map(h => <th key={h}>{h}</th>)}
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
                        __html: line.replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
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
            placeholder="Ví dụ: Xem dữ liệu Inspection ngày 21/10"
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
                  {columns.slice(0, 8).map(c => <th key={c}>{c}</th>)}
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
