import { useEffect, useState, type ChangeEvent } from 'react'
import { Header } from '../GradebookConverter/Header'
import { Footer } from '../GradebookConverter/Footer'
import { Alert, Button } from '../ui'
import './EarlyYearsApp.css'

type Profile = { value: string; label: string; subjects: string[]; report_branches?: string[] }
type EarlyYearsResult = {
  grade: string; term: string; student_count: number; fields_transferred: number; attendance_students?: number; subjects: string[]; warnings: string[]
  output: { available: boolean; filename: string; download: string }
}
type ReportResult = { grade: string; branch: string; template: string; term: string; student_count: number; note: string; output: { filename: string; download: string } }

export const EarlyYearsApp = ({ onSwitch }: { onSwitch: () => void }) => {
  const [profiles, setProfiles] = useState<Profile[]>([])
  const [grade, setGrade] = useState('K1')
  const [term, setTerm] = useState('T1')
  const [files, setFiles] = useState<File[]>([])
  const [attendanceFile, setAttendanceFile] = useState<File | null>(null)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [result, setResult] = useState<EarlyYearsResult | null>(null)
  const [scoreFile, setScoreFile] = useState<File | null>(null)
  const [academicYear, setAcademicYear] = useState('2026-2027')
  const [reportBranch, setReportBranch] = useState('PL')
  const [reportBusy, setReportBusy] = useState(false)
  const [reportError, setReportError] = useState('')
  const [reportResult, setReportResult] = useState<ReportResult | null>(null)
  const [downloading, setDownloading] = useState(false)
  const apiBase = import.meta.env.VITE_API_BASE_URL || ''

  const downloadFile = async (path: string, filename: string, setDownloadError: (message: string) => void) => {
    setDownloading(true)
    setDownloadError('')
    try {
      const response = await fetch(`${apiBase}${path}`)
      if (!response.ok) {
        let message = `Download failed (${response.status}).`
        try {
          const payload = await response.json()
          if (payload.error) message = payload.error
        } catch {}
        throw new Error(message)
      }
      const file = await response.blob()
      const objectUrl = URL.createObjectURL(file)
      const link = document.createElement('a')
      link.href = objectUrl
      link.download = filename
      link.style.display = 'none'
      document.body.appendChild(link)
      link.click()
      link.remove()
      window.setTimeout(() => URL.revokeObjectURL(objectUrl), 60_000)
    } catch (reason) {
      setDownloadError(reason instanceof Error ? reason.message : 'Download failed. Please try again.')
    } finally {
      setDownloading(false)
    }
  }

  useEffect(() => {
    fetch(`${apiBase}/api/early-years/profiles/`).then(async response => {
      if (!response.ok) throw new Error()
      const data = await response.json()
      setProfiles(data.profiles || [])
    }).catch(() => setError('Early Years service is not available. Start the Django backend and reload.'))
  }, [apiBase])

  const chooseFile = (event: ChangeEvent<HTMLInputElement>) => {
    const selected = Array.from(event.target.files || [])
    const invalid = selected.find(file => !file.name.toLowerCase().endsWith('.xls'))
    if (invalid) {
      setError(`'${invalid.name}' is not a legacy .xls E-Progress workbook.`); return
    }
    const unique = new Map(files.map(file => [`${file.name}-${file.size}`, file]))
    selected.forEach(file => unique.set(`${file.name}-${file.size}`, file))
    setFiles(Array.from(unique.values())); setError(''); setResult(null)
    event.target.value = ''
  }

  const removeFile = (file: File) => setFiles(current => current.filter(item => item !== file))

  const chooseAttendanceFile = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0] || null
    if (file && !file.name.toLowerCase().endsWith('.xlsx')) {
      setError(`'${file.name}' is not an .xlsx attendance workbook.`)
      event.target.value = ''
      return
    }
    setAttendanceFile(file)
    setError('')
    setResult(null)
    event.target.value = ''
  }

  const submit = async () => {
    if (!files.length) { setError('Choose one or more .xls E-Progress workbooks.'); return }
    setBusy(true); setError(''); setResult(null)
    const data = new FormData()
    files.forEach(file => data.append('e_progress', file))
    if (attendanceFile) data.append('attendance_workbook', attendanceFile)
    data.append('grade', grade); data.append('term', term)
    try {
      const response = await fetch(`${apiBase}/api/early-years/process/`, { method: 'POST', body: data })
      const payload = await response.json()
      if (!response.ok) throw new Error(payload.error || 'Early Years import failed.')
      setResult(payload as EarlyYearsResult)
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : 'Early Years import failed.')
    } finally { setBusy(false) }
  }

  const generateReports = async () => {
    if (!scoreFile) { setReportError('ជ្រើសរើស Score System workbook ជាមុនសិន។'); return }
    setReportBusy(true); setReportError(''); setReportResult(null)
    const data = new FormData()
    data.append('scoring_workbook', scoreFile)
    data.append('grade', grade)
    data.append('branch', reportBranch)
    data.append('academic_year', academicYear)
    try {
      const response = await fetch(`${apiBase}/api/early-years/reports/`, { method: 'POST', body: data })
      const payload = await response.json()
      if (!response.ok) throw new Error(payload.error || 'បង្កើត Report Card មិនបានទេ។')
      setReportResult(payload as ReportResult)
    } catch (reason) {
      setReportError(reason instanceof Error ? reason.message : 'បង្កើត Report Card មិនបានទេ។')
    } finally { setReportBusy(false) }
  }

  const selected = profiles.find(item => item.value === grade)
  return <div className="app early-years-app">
    <Header><Button variant="secondary" size="sm" onClick={onSwitch}>G1–G9 Gradebook</Button></Header>
    <main className="app-main"><section className="early-years-panel">
      <div className="ey-heading"><span>Early Years • separate workflow</span><h2>K1–K3 E‑Progress Import</h2><p>This does not use or change E‑Gradebook files.</p></div>
      <div className="ey-controls">
        <label>Grade<select value={grade} disabled={busy} onChange={event => setGrade(event.target.value)}>{profiles.length ? profiles.map(item => <option key={item.value} value={item.value}>{item.label}</option>) : <option>K1</option>}</select></label>
        <label>Term<select value={term} disabled={busy} onChange={event => setTerm(event.target.value)}>{['T1', 'T2', 'T3', 'T4'].map(value => <option key={value} value={value}>Term {value.slice(1)}</option>)}</select></label>
      </div>
      <div className="ey-subjects"><strong>Expected subject sheets</strong><span>{selected?.subjects.join(' • ') || 'Loading profiles…'}</span></div>
      <label className="ey-upload"><input type="file" multiple accept=".xls,application/vnd.ms-excel" onChange={chooseFile} disabled={busy}/><strong>Choose E‑Progress .xls files</strong><small>Add separate English, Khmer, Math, Science, or CP files for the same class and term</small></label>
      <label className="ey-upload ey-attendance-upload"><input type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={chooseAttendanceFile} disabled={busy}/><strong>Optional: upload Attendance workbook (.xlsx)</strong><small>{attendanceFile ? `Selected: ${attendanceFile.name}` : 'Attendance is matched by Student ID (or name) and added to the Score System. The Report Card reads it from that Score System.'}</small></label>
      {files.length > 0 && <ul className="ey-file-list">{files.map(file => <li key={`${file.name}-${file.size}`}><span>{file.name}</span><button type="button" onClick={() => removeFile(file)} disabled={busy} aria-label={`Remove ${file.name}`}>×</button></li>)}</ul>}
      {error && <Alert type="error" message={error}/>} 
      <Button onClick={submit} disabled={!files.length || busy} className="ey-action">{busy ? 'Converting and importing…' : `Create ${term.replace('T', 'Term ')} Score System`}</Button>
      {result && <div className="ey-result"><h3>Import complete</h3><p>{result.student_count} students · {result.fields_transferred} verified outcome values transferred{result.attendance_students ? ` · Attendance imported for ${result.attendance_students} students` : ''}</p><button type="button" className="ey-download" disabled={downloading} onClick={() => void downloadFile(result.output.download, result.output.filename, setError)}>{downloading ? 'Downloading…' : `Download ${result.output.filename}`}</button><h4>Notes</h4><ul>{result.warnings.map((note, index) => <li key={index}>{note}</li>)}</ul></div>}
      <div className="ey-report-flow">
        <div className="ey-heading"><span>ជំហានបន្ទាប់</span><h2>បង្កើត Report Card ពី Score System</h2><p>បន្ទាប់ពីបានបញ្ចូលពិន្ទុក្នុង Score System និង Save ក្នុង Excel រួច សូម upload file នេះដើម្បីបង្កើតកាត។</p></div>
        <div className="ey-controls">
          <label>Grade<select value={grade} disabled={reportBusy || busy} onChange={event => { setGrade(event.target.value); setReportResult(null) }}>{profiles.length ? profiles.map(item => <option key={item.value} value={item.value}>{item.value}</option>) : <option>K1</option>}</select></label>
          <label>Branch<select value={reportBranch} disabled={reportBusy} onChange={event => { setReportBranch(event.target.value); setReportResult(null) }}>{(selected?.report_branches || ['PL', 'BMC', 'CAR', 'CKD', 'GPP', 'PPT']).map(value => <option key={value} value={value}>{value}</option>)}</select></label>
          <label>Academic Year<input value={academicYear} disabled={reportBusy} onChange={event => setAcademicYear(event.target.value)} /></label>
        </div>
        <label className="ey-upload"><input type="file" accept=".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel.sheet.macroEnabled.12" disabled={reportBusy} onChange={event => { const file = event.target.files?.[0] || null; setScoreFile(file); setReportResult(null); setReportError(''); event.target.value = '' }} /><strong>ជ្រើសរើស Score System (.xlsx / .xlsm)</strong><small>{scoreFile ? `បានជ្រើស៖ ${scoreFile.name}` : 'ជ្រើសរើស workbook ដែលបានបញ្ចូលពិន្ទុ និង Save រួច'}</small></label>
        <p className="ey-report-note">ពិន្ទុ មធ្យមភាគ និងវត្តមានអានពីតម្លៃដែលបាន Save ក្នុង Score System; workbook មិនត្រូវបាន Recalculate ឬកែប្រែទេ។ Letter Grade តាមពិន្ទុនីមួយៗត្រូវបាន map តាម grading scale លើកាត។ បើលទ្ធផលរូបមន្តទទេ សូមបើកក្នុង Excel, Recalculate និង Save ជាមុន។ Template កាតបច្ចុប្បន្នគាំទ្រ Term 1។</p>
        {reportError && <Alert type="error" message={reportError} />}
        <Button onClick={generateReports} disabled={!scoreFile || reportBusy} className="ey-action">{reportBusy ? 'កំពុងបង្កើត Report Card…' : 'បង្កើត Report Card ពី Score System'}</Button>
        {reportResult && <div className="ey-result"><h3>បង្កើតកាតបានរួចរាល់</h3><p>{reportResult.grade} · Branch {reportResult.branch} · Template {reportResult.template} · {reportResult.student_count} នាក់ · Term 1</p><button type="button" className="ey-download" disabled={downloading} onClick={() => void downloadFile(reportResult.output.download, reportResult.output.filename, setReportError)}>{downloading ? 'កំពុងទាញយក…' : `Download ${reportResult.output.filename}`}</button><p>{reportResult.note}</p></div>}
      </div>
    </section></main>
    <Footer />
  </div>
}
