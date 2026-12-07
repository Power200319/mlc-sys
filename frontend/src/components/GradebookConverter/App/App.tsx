import { useState, useCallback, useEffect } from 'react'
import type { Result, GradeOption, Output, BranchOption } from '../../../types'
import { printPackages } from '../../../utils/helpers'
import { useFileSelection, useProcessing } from '../../../hooks'
import { Header } from '../Header'
import { PackageSelector } from '../PackageSelector'
import { GradeSelector } from '../GradeSelector'
import { ScoringWorkbookUpload } from '../ScoringWorkbookUpload'
import { FileDropZone } from '../FileDropZone'
import { ActionBar } from '../ActionBar'
import { ResultSection } from '../ResultSection'
import { Footer } from '../Footer'
import { Alert } from '../../ui/Alert'
import { EarlyYearsApp } from '../../EarlyYears'
import './App.css'

const App = () => {
  const [workflow, setWorkflow] = useState<'gradebook' | 'early-years'>('gradebook')
  const [inputMode, setInputMode] = useState<'e-grade' | 'scoring'>('e-grade')
  const [printStage, setPrintStage] = useState('P1')
  const [grade, setGrade] = useState(6)
  const [grades, setGrades] = useState<GradeOption[]>([])
  const [reportPeriods, setReportPeriods] = useState<string[]>(['Q1', 'Q3'])
  const [reportBranches, setReportBranches] = useState<BranchOption[]>([{ value: 'PL', label: 'PL' }])
  const [directPeriod, setDirectPeriod] = useState('Q1')
  const [directBranch, setDirectBranch] = useState('PL')
  const [academicYear, setAcademicYear] = useState('2026-2027')
  const [directScoringFile, setDirectScoringFile] = useState<File | null>(null)
  const [directAttendanceFile, setDirectAttendanceFile] = useState<File | null>(null)
  const [scoringWorkbook, setScoringWorkbook] = useState<File | null>(null)
  const [generatingReports, setGeneratingReports] = useState(false)
  const [taskMessage, setTaskMessage] = useState('')
  const [taskElapsed, setTaskElapsed] = useState('')

  const { files, addFiles, removeFile, clearAllFiles } = useFileSelection()
  const { processing, progress, error, result, startProcessing, updateProgress, finishProcessing, setError, reset } =
    useProcessing()

  const selectedPackage = printPackages.find((p) => p.value === printStage) || printPackages[0]

  useEffect(() => {
    if (!generatingReports) {
      setTaskElapsed('')
      return
    }
    const startedAt = Date.now()
    const updateElapsed = () => {
      const seconds = Math.floor((Date.now() - startedAt) / 1000)
      setTaskElapsed(seconds < 60 ? `${seconds} វិនាទី` : `${Math.floor(seconds / 60)} នាទី ${seconds % 60} វិនាទី`)
    }
    updateElapsed()
    const timer = window.setInterval(updateElapsed, 1000)
    return () => window.clearInterval(timer)
  }, [generatingReports])

  const waitForTask = async (apiBase: string, taskId: string, branch: string, onStatus: (message: string) => void) => {
    while (true) {
      const response = await fetch(`${apiBase}/api/tasks/${taskId}/`)
      const state = await response.json()
      if (!response.ok) throw new Error(state.error || 'Could not read the queued task status.')
      if (state.status === 'complete') return state.result
      if (state.status === 'failed') throw new Error(state.error || 'The queued task failed.')
      onStatus(state.status === 'queued'
        ? `QUEUED:${state.queue_position ? ` លេខរៀងទី ${state.queue_position}` : ''}${state.active_branch ? ` · កំពុងបង្កើតសាខា ${state.active_branch} មុន` : ''}`
        : `RUNNING:${state.branch || branch}`)
      await new Promise((resolve) => window.setTimeout(resolve, 2000))
    }
  }

  useEffect(() => {
    const fetchGrades = async () => {
      try {
        const apiBase = import.meta.env.VITE_API_BASE_URL || ''
        const response = await fetch(`${apiBase}/api/grades/`)
        if (response.ok) {
          const data = await response.json()
          setGrades(data.grades || [])
        }
      } catch {
        // Silently fail; grades will be empty and selector shows loading
      }
    }
    fetchGrades()
  }, [])

  useEffect(() => {
    const fetchReportOptions = async () => {
      try {
        const apiBase = import.meta.env.VITE_API_BASE_URL || ''
        const response = await fetch(`${apiBase}/api/report-options/?grade=${grade}`)
        const data = await response.json()
        if (response.ok) {
          const periods = (data.periods || []).filter((period: string) => period === 'Q1' || period === 'Q3')
          const branches = data.branches || []
          setReportPeriods(periods)
          setReportBranches(branches)
          setDirectPeriod((previous) => periods.includes(previous) ? previous : periods[0] || 'Q1')
          setDirectBranch((previous) => branches.some((branch: BranchOption) => branch.value === previous) ? previous : branches[0]?.value || '')
        }
      } catch {
        // Defaults keep PL Q1 available while the API is offline.
      }
    }
    fetchReportOptions()
  }, [grade])

  const handleAddFiles = useCallback(
    (incoming?: FileList | File[]) => {
      const result = addFiles(incoming)
      if (result?.error) {
        setError(result.error)
      }
    },
    [addFiles, setError]
  )

  const handleScoringChange = useCallback((file: File | null) => {
    setScoringWorkbook(file)
    setError('')
  }, [setError])

  const handlePrintStageChange = useCallback((stage: string) => {
    // A result belongs only to the package that created it. Keeping it visible
    // after changing packages could offer a card action for the wrong period.
    setPrintStage(stage)
    reset()
  }, [reset])

  const handleInputModeChange = (mode: 'e-grade' | 'scoring') => {
    setInputMode(mode)
    clearAllFiles()
    setScoringWorkbook(null)
    setDirectScoringFile(null)
    setDirectAttendanceFile(null)
    setError('')
    reset()
  }

  const processGradebooks = async () => {
    if (!files.length) {
      setError('Please add at least one E-gradebook file before importing.')
      return
    }
    if (selectedPackage.requiresScoring && !scoringWorkbook) {
      setError(`Print ${printStage.slice(1)} requires a continued scoring workbook. Please upload the .xlsm file from the previous print.`)
      return
    }

    startProcessing()

    const data = new FormData()
    files.forEach((file) => data.append('gradebooks', file))
    data.append('period', selectedPackage.period)
    data.append('print_stage', selectedPackage.value)
    data.append('grade', String(grade))
    if (scoringWorkbook) data.append('scoring_workbook', scoringWorkbook)

    let processingNotice: number | undefined
    try {
      updateProgress('កំពុងផ្ទុកឯកសារ និងពិនិត្យទិន្នន័យ…', 30)
      const apiBase = import.meta.env.VITE_API_BASE_URL || ''
      processingNotice = window.setTimeout(() => {
        updateProgress('កំពុងរៀបចំឯកសារពិន្ទុ…', 70)
      }, 1200)
      const response = await fetch(`${apiBase}/api/process/`, { method: 'POST', body: data })
      window.clearTimeout(processingNotice)
      const payload = await response.json()
      if (!response.ok) throw new Error(payload.error || 'Import failed. Please try again.')
      updateProgress('បានដាក់ចូលជួរដំណើរការ…', 50)
      const resultPayload = await waitForTask(apiBase, payload.task_id, 'Scoring', (message) => updateProgress(
        message.startsWith('QUEUED:')
          ? `កំពុងរង់ចាំដំណើរការ Scoring${message.slice(7)}…`
          : 'កំពុងដំណើរការ Scoring…',
        65,
      ))
      updateProgress('កំពុងបញ្ចប់…', 90)
      finishProcessing(true, resultPayload as Result)
    } catch (requestError) {
      finishProcessing(false, requestError instanceof Error ? requestError : new Error('An unexpected error occurred.'))
    } finally {
      if (processingNotice !== undefined) window.clearTimeout(processingNotice)
    }
  }

  const generateDirectReports = async () => {
    if (!directScoringFile) {
      setError('Choose your existing .xlsm scoring workbook first.')
      return
    }
    if (!academicYear.trim()) {
      setError('Enter the academic year shown on the report card.')
      return
    }
    setGeneratingReports(true)
    setTaskMessage('កំពុងផ្ទុកឯកសារចូលជួរបង្កើតកាត…')
    setError('')
    const data = new FormData()
    data.append('grade', String(grade))
    data.append('period', directPeriod)
    data.append('branch', directBranch)
    data.append('academic_year', academicYear.trim())
    data.append('scoring_workbook', directScoringFile)
    if (directAttendanceFile) data.append('attendance_workbook', directAttendanceFile)
    try {
      const apiBase = import.meta.env.VITE_API_BASE_URL || ''
      const response = await fetch(`${apiBase}/api/generate-reports/`, { method: 'POST', body: data })
      const payload = await response.json()
      if (!response.ok) throw new Error(payload.error || 'Student card generation failed.')
      const resultPayload = await waitForTask(apiBase, payload.task_id, directBranch, (message) => setTaskMessage(
        message.startsWith('QUEUED:')
          ? `សាខា ${directBranch} កំពុងរង់ចាំបង្កើតកាត${message.slice(7)}…`
          : `កំពុងបង្កើត Report Card សម្រាប់សាខា ${message.slice(8) || directBranch}…`,
      ))
      const directResult: Result = {
        job_id: resultPayload.job_id,
        print_stage: directPeriod === 'Q3' ? 'P3' : 'P1',
        period: directPeriod,
        grade,
        grade_label: resultPayload.grade_label,
        report_branches: resultPayload.report_branches,
        print_label: `Report Cards ${directPeriod}`,
        student_count: resultPayload.student_count,
        populated_students: resultPayload.student_count,
        subjects: resultPayload.subjects || [],
        warnings: resultPayload.warnings || [],
        outputs: {
          scoring: { available: false },
          report_cards: resultPayload.report_cards as Output,
        },
      }
      finishProcessing(true, directResult)
    } catch (requestError) {
      setError(requestError instanceof Error ? requestError.message : 'Student card generation failed.')
    } finally {
      setGeneratingReports(false)
      setTaskMessage('')
    }
  }

  const generateReportsFromReview = async (branch: string, reviewedWorkbook: File, attendanceFile?: File | null) => {
    if (!result) return
    setGeneratingReports(true)
    setTaskMessage('កំពុងផ្ទុកឯកសារចូលជួរបង្កើតកាត…')
    setError('')
    const data = new FormData()
    data.append('job_id', result.job_id)
    data.append('grade', String(result.grade))
    data.append('branch', branch)
    data.append('scoring_workbook', reviewedWorkbook)
    if (attendanceFile) data.append('attendance_workbook', attendanceFile)
    try {
      const apiBase = import.meta.env.VITE_API_BASE_URL || ''
      const response = await fetch(`${apiBase}/api/generate-reports/`, { method: 'POST', body: data })
      const payload = await response.json()
      if (!response.ok) throw new Error(payload.error || 'Student card generation failed.')
      const resultPayload = await waitForTask(apiBase, payload.task_id, branch, (message) => setTaskMessage(
        message.startsWith('QUEUED:')
          ? `សាខា ${branch} កំពុងរង់ចាំបង្កើតកាត${message.slice(7)}…`
          : `កំពុងបង្កើត Report Card សម្រាប់សាខា ${message.slice(8) || branch}…`,
      ))
      finishProcessing(true, {
        ...result,
        warnings: [...result.warnings, ...(resultPayload.warnings || [])],
        outputs: { ...result.outputs, report_cards: resultPayload.report_cards },
      })
    } catch (requestError) {
      setError(requestError instanceof Error ? requestError.message : 'Student card generation failed.')
    } finally {
      setGeneratingReports(false)
      setTaskMessage('')
    }
  }

  if (workflow === 'early-years') return <EarlyYearsApp onSwitch={() => setWorkflow('gradebook')} />

  return (
    <div className="app">
      <Header><button className="workflow-switch" type="button" onClick={() => setWorkflow('early-years')}>Early Years K1–K3</button></Header>

      <main className="app-main">
        <div className="layout">
          <aside className="sidebar">
            <GradeSelector
              selectedGrade={grade}
              onChange={setGrade}
              grades={grades}
              disabled={processing}
            />
            <div className="input-mode-picker" role="group" aria-label="Choose input type">
              <button type="button" className={inputMode === 'e-grade' ? 'active' : ''} onClick={() => handleInputModeChange('e-grade')} disabled={processing || generatingReports}>E-Gradebooks</button>
              <button type="button" className={inputMode === 'scoring' ? 'active' : ''} onClick={() => handleInputModeChange('scoring')} disabled={processing || generatingReports}>Existing Scoring</button>
            </div>
            {inputMode === 'e-grade' && <PackageSelector selectedValue={printStage} onChange={handlePrintStageChange} disabled={processing} />}

            <div className="sidebar-footer">
              <p className="sidebar-hint">Select grade and print package to begin</p>
            </div>
          </aside>

          <section className="content" aria-labelledby="content-title">
            <header className="content-header">
              <h2 id="content-title">
                {inputMode === 'e-grade' ? `${selectedPackage.label}: ${selectedPackage.subtitle}` : 'Generate Report Cards from Scoring'}
              </h2>
              <p className="content-description">{inputMode === 'e-grade' ? selectedPackage.description : 'Already have a reviewed scoring workbook? Upload it here to create report cards directly without uploading E-Gradebooks.'}</p>
            </header>

            {inputMode === 'e-grade' && selectedPackage.requiresScoring && (
              <ScoringWorkbookUpload
                file={scoringWorkbook}
                onChange={handleScoringChange}
                disabled={processing}
                required
              />
            )}

            {inputMode === 'e-grade' && <FileDropZone
              files={files}
              onAddFiles={handleAddFiles}
              onRemoveFile={removeFile}
              onClearAll={clearAllFiles}
              disabled={processing}
            />}

            {inputMode === 'scoring' && <section className="direct-report-form" aria-label="Generate from existing scoring workbook">
              <label htmlFor="direct-period">Quarter</label>
              <select id="direct-period" value={directPeriod} onChange={(event) => setDirectPeriod(event.target.value)} disabled={generatingReports}>
                {reportPeriods.map((period) => <option key={period} value={period}>{period}</option>)}
              </select>
              <label htmlFor="direct-branch">Branch</label>
              <select id="direct-branch" value={directBranch} onChange={(event) => setDirectBranch(event.target.value)} disabled={generatingReports || reportBranches.length === 0}>
                {reportBranches.map((branch) => <option key={branch.value} value={branch.value}>{branch.label}</option>)}
              </select>
              <label htmlFor="academic-year">Academic Year</label>
              <input id="academic-year" value={academicYear} onChange={(event) => setAcademicYear(event.target.value)} placeholder="2026-2027" disabled={generatingReports} />
              <label htmlFor="direct-scoring-file">Scoring Workbook (.xlsm)</label>
              <input id="direct-scoring-file" type="file" accept=".xlsm,application/vnd.ms-excel.sheet.macroEnabled.12" disabled={generatingReports} onChange={(event) => {
                const file = event.currentTarget.files?.[0] || null
                setDirectScoringFile(file && file.name.toLowerCase().endsWith('.xlsm') ? file : null)
                event.currentTarget.value = ''
                setError('')
              }} />
              <span className="direct-report-file-name">Report-card data comes from this scoring workbook. If saved formula results are missing, the system recalculates its existing formulas in a temporary copy; the uploaded workbook is unchanged.</span>
              {directScoringFile && <span className="direct-report-file-name">Selected: {directScoringFile.name}</span>}
              <label htmlFor="direct-attendance-file">Attendance Workbook (.xlsx, optional)</label>
              <input id="direct-attendance-file" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" disabled={generatingReports} onChange={(event) => {
                const file = event.currentTarget.files?.[0] || null
                setDirectAttendanceFile(file && file.name.toLowerCase().endsWith('.xlsx') ? file : null)
                event.currentTarget.value = ''
                setError('')
              }} />
              <span className="direct-report-file-name">Optional: upload class attendance to fill each student’s attendance fields by ID. Without it, attendance comes from the scoring workbook.</span>
              {directAttendanceFile && <span className="direct-report-file-name">Selected: {directAttendanceFile.name}</span>}
              <button type="button" className="btn btn-primary" onClick={generateDirectReports} disabled={generatingReports || !directScoringFile || !directBranch || !academicYear.trim()}>
                {generatingReports ? 'Generating Student Cards…' : 'Generate Report Cards'}
              </button>
            </section>}

            {error && <Alert type="error" message={error} />}
            {(taskMessage || (processing && progress)) && <div className="task-modal-backdrop" role="presentation">
              <section className="task-modal" role="dialog" aria-modal="true" aria-live="polite" aria-labelledby="task-modal-title">
                <div className="task-modal-spinner" aria-hidden="true" />
                <h2 id="task-modal-title">កំពុងដំណើរការ</h2>
                <p className="task-modal-message">{taskMessage || progress?.stage}</p>
                <p className="task-elapsed">បានចំណាយពេល៖ {taskElapsed || 'កំពុងដំណើរការ'} · កំពុងវាស់ពេល</p>
                <div className="task-indeterminate-bar"><span /></div>
                <p className="task-modal-hint">សូមរង់ចាំ កុំបិទទំព័រនេះ។</p>
              </section>
            </div>}

            {inputMode === 'e-grade' && <ActionBar
              onProcess={processGradebooks}
              processing={processing}
              progress={progress}
              disabled={!files.length}
              label={selectedPackage.label}
            />}

            {result && <ResultSection
              key={result.job_id}
              result={result}
              onGenerateReports={inputMode === 'e-grade' ? generateReportsFromReview : undefined}
              generatingReports={generatingReports}
            />}
          </section>
        </div>
      </main>

      <Footer />
    </div>
  )
}

export default App
