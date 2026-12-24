import React, { useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import { BarChart3, Bot, FileSpreadsheet, Send, Trash2, Upload } from 'lucide-react'

export default function App() {
  const [sheets, setSheets] = useState([])
  const [active, setActive] = useState(0)
  const [fileName, setFileName] = useState('')
  const [messages, setMessages] = useState([
    { role: 'assistant', text: 'Tải file Excel lên, sau đó hỏi tôi bất cứ câu hỏi nào về dữ liệu.' }
  ])
  const [question, setQuestion] = useState('')
  const inputRef = useRef(null)

  const rows = sheets[active]?.rows || []
  const columns = useMemo(() => {
    if (!rows.length) return []
    return [...new Set(rows.flatMap((r) => Object.keys(r)))]
  }, [rows])

  async function loadFile(file) {
    if (!file) return
    setFileName(file.name)
    const buffer = await file.arrayBuffer()
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true })
    const loaded = workbook.SheetNames.map((name) => {
      const ws = workbook.Sheets[name]
      return {
        name,
        rows: XLSX.utils.sheet_to_json(ws, { defval: '', raw: false, blankrows: false }),
        grid: XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, blankrows: false })
      }
    })
    setSheets(loaded)
    setActive(0)
    setMessages([{ role: 'assistant', text: `Đã đọc **${file.name}** gồm ${loaded.length} sheet. Mọi câu hỏi sẽ tìm trên toàn bộ workbook, không chỉ sheet đang xem.` }])
  }

  function analyze(text) {
    if (!sheets.length) return 'Bạn hãy tải file Excel trước.'

    const normalize = (value) => String(value ?? '')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/gi, 'd')
      .toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim()
    const q = normalize(text)
    const stopWords = new Set(['cho','toi','toi','hay','giup','la','co','bao','nhieu','nao','nhat','nhi','trong','cua','tren','duoi','theo','tat','ca','file','excel','sheet','du','lieu','dong','cot','ban','ghi','tong','so','gia','tri','muc','do','phan','tich','kiem','tra','xem','tim','liet','ke','hien','thi','vui','long','ngay','thang','nam','va','voi','mot','cac','nhung','tai','toan','bo'])
    const tokens = q.split(/\s+/).filter(t => t.length > 1 && !stopWords.has(t))
    const allRows = sheets.flatMap(sheet => sheet.rows.map((row, index) => ({ sheet: sheet.name, row: index + 1, data: row })))
    const allColumns = [...new Set(allRows.flatMap(item => Object.keys(item.data)))]
    const dateMatch = text.match(/(?:ngày\s*)?(\d{1,2})[./-](\d{1,2})(?:[./-](\d{2,4}))?/i)
    const numberValue = (value) => {
      if (typeof value === 'number' && Number.isFinite(value)) return value
      let raw = String(value ?? '').trim().replace(/\s/g, '').replace(/[^\d,.-]/g, '')
      if (!raw || !/\d/.test(raw)) return null
      if (raw.includes(',') && raw.includes('.')) raw = raw.lastIndexOf(',') > raw.lastIndexOf('.') ? raw.replace(/\./g, '').replace(',', '.') : raw.replace(/,/g, '')
      else if (raw.includes(',')) raw = /^-?\d{1,3}(,\d{3})+$/.test(raw) ? raw.replace(/,/g, '') : raw.replace(',', '.')
      const n = Number(raw)
      return Number.isFinite(n) ? n : null
    }
    const fmt = (n) => new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 4 }).format(n)
    const columnScores = allColumns.map(column => {
      const normalizedColumn = normalize(column)
      const score = tokens.reduce((sum, token) => sum + (normalizedColumn === token ? 5 : normalizedColumn.includes(token) ? 3 : token.includes(normalizedColumn) && normalizedColumn.length > 2 ? 1 : 0), 0)
      return { column, score }
    }).sort((a,b) => b.score - a.score)
    const matchedColumn = columnScores[0]?.score > 0 ? columnScores[0].column : null
    const intent = /\b(bao nhieu dong|bao nhieu ban ghi|tong so dong|so dong|count rows|row count)\b/.test(q) ? 'countRows'
      : /\b(bao nhieu|dem|count|so luong|tong so)\b/.test(q) ? 'count'
      : /\b(tong|sum|cong|total|doanh thu|chi phi)\b/.test(q) ? 'sum'
      : /\b(trung binh|average|avg|mean)\b/.test(q) ? 'average'
      : /\b(cao nhat|lon nhat|max|maximum|nhieu nhat)\b/.test(q) ? 'max'
      : /\b(thap nhat|nho nhat|min|minimum|it nhat)\b/.test(q) ? 'min' : null

    if (/\b(ten cot|cac cot|bao nhieu cot|cot nao)\b/.test(q)) {
      return `Workbook có ${allColumns.length} tên cột khác nhau: **${allColumns.join(', ')}**.`
    }
    if (intent === 'countRows' || (intent === 'count' && !matchedColumn)) {
      return `Toàn bộ workbook có **${allRows.length} dòng dữ liệu** trên **${sheets.length} sheet**.`
    }

    if (intent && ['sum','average','max','min'].includes(intent)) {
      let candidates = allRows
      if (dateMatch) {
        const [_, a, b] = dateMatch
        candidates = candidates.filter(item => Object.values(item.data).some(v => {
          const value = normalize(v)
          return value.includes(`${Number(a)} ${Number(b)}`) || value.includes(`${Number(b)} ${Number(a)}`) || value.includes(`${a}/${b}`) || value.includes(`${a}-${b}`) || value.includes(`${a}.${b}`)
        }))
      }
      const values = candidates.map(item => ({ ...item, value: numberValue(item.data[matchedColumn]) })).filter(item => item.value !== null)
      if (!matchedColumn) return 'Mình chưa xác định được cột số liệu cần tính. Hãy nêu tên cột, ví dụ: “Tổng cột Amount”.'
      if (!values.length) return `Không tìm thấy giá trị dạng số trong cột **${matchedColumn}**${dateMatch ? ` cho ngày ${dateMatch[1]}/${dateMatch[2]}` : ''}.`
      let result
      if (intent === 'sum') result = values.reduce((sum,item) => sum + item.value, 0)
      if (intent === 'average') result = values.reduce((sum,item) => sum + item.value, 0) / values.length
      if (intent === 'max') result = Math.max(...values.map(item => item.value))
      if (intent === 'min') result = Math.min(...values.map(item => item.value))
      const label = {sum:'Tổng',average:'Trung bình',max:'Giá trị lớn nhất',min:'Giá trị nhỏ nhất'}[intent]
      const evidenceRows = intent === 'max' || intent === 'min' ? values.filter(item => item.value === result) : values.slice(0, 20)
      const evidence = evidenceRows.slice(0, 20).map(item => ({Sheet:item.sheet,'Dòng':item.row,[matchedColumn]:item.data[matchedColumn]}))
      return { table:true, title:`${label} của cột ${matchedColumn}: **${fmt(result)}** (tính từ ${values.length} giá trị số).`, headers:['Sheet','Dòng',matchedColumn], records:evidence }
    }

    if (intent === 'count' && matchedColumn) {
      const count = allRows.filter(item => String(item.data[matchedColumn] ?? '').trim() !== '').length
      return `Cột **${matchedColumn}** có **${count} dòng có dữ liệu** trên toàn bộ workbook.`
    }

    let matches = allRows.filter(item => {
      const values = Object.entries(item.data).map(([key,value]) => `${key} ${value}`).join(' ')
      const haystack = normalize(values)
      return tokens.length ? tokens.every(token => haystack.includes(token)) : true
    })
    if (dateMatch) {
      const a = Number(dateMatch[1]), b = Number(dateMatch[2])
      matches = matches.filter(item => Object.values(item.data).some(value => {
        const v = String(value ?? '')
        return new RegExp(`(^|\\D)${a}[./-]${b}(?:[./-]\\d{2,4})?(\\D|$)`).test(v) || new RegExp(`(^|\\D)${b}[./-]${a}(?:[./-]\\d{2,4})?(\\D|$)`).test(v)
      }))
    }
    if (matches.length) {
      const records = matches.slice(0, 200).map(item => ({ Sheet:item.sheet, 'Dòng':item.row, ...item.data }))
      return { table:true, title:`Tìm thấy ${matches.length} dòng phù hợp trên toàn bộ workbook${matches.length > 200 ? ' (đang hiển thị 200 dòng đầu)' : ''}.`, headers:['Sheet','Dòng',...allColumns], records }
    }
    return `Chưa tìm thấy dữ liệu phù hợp trên ${sheets.length} sheet. Hãy thử dùng tên cột, tên xưởng, mã máy hoặc một từ khóa có trong file.`
  }

  function send() {
    const text = question.trim()
    if (!text) return
    const result = analyze(text)
    const normalizedResult = typeof result === 'string'
      ? null
      : {
          ...result,
          headers: result.headers || (
            result.records?.[0]
              ? Object.keys(result.records[0])
              : []
          )
        }
    setMessages((m) => [
      ...m,
      { role: 'user', text },
      normalizedResult === null
        ? { role: 'assistant', text: result }
        : { role: 'assistant', table: true, title: normalizedResult.title, headers: normalizedResult.headers, records: normalizedResult.records }
    ])
    setQuestion('')
  }

  return (
    <main className="app">
      <aside className="sidebar">
        <div className="brand"><div className="brand-icon"><BarChart3 size={22} /></div><span>MM-AI</span></div>
        <button className="upload-btn" onClick={() => inputRef.current?.click()}><Upload size={18} /> Tải file Excel</button>
        <input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" hidden onChange={(e) => loadFile(e.target.files[0])} />
        {fileName && (
          <div className="file-card">
            <FileSpreadsheet size={20} /><div><b>{fileName}</b><small>{sheets.length} sheet • {rows.length} dòng</small></div>
          </div>
        )}
        <div className="sheets">
          {sheets.map((s, i) => <button key={s.name} className={i === active ? 'sheet active' : 'sheet'} onClick={() => setActive(i)}>{s.name}</button>)}
        </div>
        <button className="clear" onClick={() => { setSheets([]); setFileName(''); setMessages([{ role: 'assistant', text: 'Tải file Excel lên để bắt đầu.' }]) }}><Trash2 size={16} /> Xóa dữ liệu</button>
      </aside>

      <section className="chat">
        <header><div><Bot size={20} /><b>Trợ lý phân tích dữ liệu</b></div><span>{active >= 0 && sheets[active] ? sheets[active].name : 'Chưa có sheet'}</span></header>
        <div className="messages">
          {messages.map((m, i) => (
            <div key={i} className={`message ${m.role}`}>
              <div className="avatar">{m.role === 'assistant' ? <Bot size={17} /> : 'Bạn'}</div>
              <div className="bubble">
                {m.table ? (
                  <>
                    <p><strong>{m.title}</strong></p>
                    <div className="result-table-wrap">
                      <table className="result-table">
                        {(() => {
                          const headers = m.headers?.length
                            ? m.headers
                            : (m.records?.[0] ? Object.keys(m.records[0]) : [])
                          return (
                            <>
                              <thead><tr>{headers.map((header) => <th key={header}>{header}</th>)}</tr></thead>
                              <tbody>{m.records.map((record, j) => (
                                <tr key={j}>
                                  {headers.map((header) => <td key={header}>{record[header] ?? ''}</td>)}
                                </tr>
                              ))}</tbody>
                            </>
                          )
                        })()}
                      </table>
                    </div>
                  </>
                ) : m.text.split('\n').map((line, j) => (
                  <p key={j} dangerouslySetInnerHTML={{ __html: line.replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>') }} />
                ))}
              </div>
            </div>
          ))}
        </div>
        <div className="composer"><input value={question} onChange={(e) => setQuestion(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && send()} placeholder="Hỏi dữ liệu: tổng doanh thu, dòng cao nhất…" /><button onClick={send} aria-label="Gửi"><Send size={19} /></button></div>
      </section>

      {rows.length > 0 && <aside className="preview"><h3>Xem dữ liệu</h3><div className="table-wrap"><table><thead><tr>{columns.slice(0, 8).map((c) => <th key={c}>{c}</th>)}</tr></thead><tbody>{rows.slice(0, 15).map((r, i) => <tr key={i}>{columns.slice(0, 8).map((c) => <td key={c}>{String(r[c] ?? '')}</td>)}</tr>)}</tbody></table></div></aside>}
    </main>
  )
}
