import { useState } from 'react'
import type { Result } from '../../../types'
import { Card, CardHeader, CardBody } from '../../ui'
import './ResultSection.css'

export interface ResultSectionProps {
  result: Result
  onGenerateReports?: (branch: string, scoringWorkbook: File, attendanceWorkbook?: File | null) => void
  generatingReports?: boolean
}

export const ResultSection = ({ result, onGenerateReports, generatingReports = false }: ResultSectionProps) => {
  const branches = result.report_branches || []
  const [branchPickerOpen, setBranchPickerOpen] = useState(false)
  const [selectedBranch, setSelectedBranch] = useState(branches[0]?.value || '')
  const [reviewedScoringWorkbook, setReviewedScoringWorkbook] = useState<File | null>(null)
  const [attendanceWorkbook, setAttendanceWorkbook] = useState<File | null>(null)

  const scoringOutput = result.outputs.scoring
  const reportOutput = result.outputs.report_cards
  const apiBase = (import.meta.env.VITE_API_BASE_URL || '').replace(/\/$/, '')
  const downloadUrl = (path: string) => {
    const url = /^https?:\/\//i.test(path) ? path : `${apiBase}${path}`
    const separator = url.includes('?') ? '&' : '?'
    return `${url}${separator}grade=${encodeURIComponent(result.grade)}`
  }

  return (
    <section className="result-section" aria-live="polite">
      <Card variant="elevated" className="result-card success">
        <CardHeader
          icon={
            <span className="card-header-icon success" aria-hidden="true">
              <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="2.5">
                <path d="M16 4L8 12L4 8" />
              </svg>
            </span>
          }
          title={`${result.print_label || result.period} Complete`}
          subtitle={
            <p className="result-summary">
              {result.grade_label} · {result.subjects.length} subject{result.subjects.length !== 1 ? 's' : ''} imported ·{' '}
              {result.student_count} student{result.student_count !== 1 ? 's' : ''} processed
              {typeof result.processing_seconds === 'number' && <> · completed in {result.processing_seconds}s</>}
            </p>
          }
        />

        <CardBody className="result-subjects">
          <h4>Imported Subjects</h4>
          <ul className="subject-chips">
            {result.subjects.map((subject) => (
              <li key={subject.name} className="subject-chip">
                <span>{subject.name}</span>
                {subject.source_period && (
                  <span className="subject-period">{subject.source_period}</span>
                )}
              </li>
            ))}
          </ul>
        </CardBody>

        <CardBody className="result-downloads">
          {scoringOutput.available && scoringOutput.download && (
            <a
              href={downloadUrl(scoringOutput.download)}
              className="btn btn-secondary btn-lg download-btn"
              download
            >
              <span className="btn-icon" aria-hidden="true">
                <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5">
                  <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V8L14 3z" />
                  <path d="M14 3V8H19" />
                </svg>
              </span>
              <div className="download-btn-content">
                <span>Download Scoring Workbook</span>
                <span className="download-btn-meta">{scoringOutput.filename}</span>
              </div>
            </a>
          )}

          {reportOutput.available && reportOutput.download && (
            <>
              <a
                href={downloadUrl(reportOutput.download)}
                className="btn btn-primary btn-lg download-btn"
                download
              >
                <span className="btn-icon" aria-hidden="true">
                  <svg width="20" height="20" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5">
                    <path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V8L14 3z" />
                    <path d="M14 3V8H19" />
                  </svg>
                </span>
                <div className="download-btn-content">
                  <span>Download {reportOutput.branch ? `${reportOutput.branch} Branch ` : ''}Student PDFs{reportOutput.teacher_comments_included ? ' (Report Card + Teacher Comments)' : ''} (ZIP)</span>
                  <span className="download-btn-meta">{reportOutput.count} students · one PDF each</span>
                </div>
              </a>
              {onGenerateReports && (
                <button
                  className="btn btn-secondary btn-sm"
                  type="button"
                  onClick={() => setBranchPickerOpen((open) => !open)}
                  disabled={generatingReports}
                >
                  {generatingReports ? 'Generating with reviewed scoring…' : 'Generate again with reviewed scoring'}
                </button>
              )}
            </>
          )}

          {!reportOutput.available && (
            <div className="alert alert-warning">
              <span className="alert-icon" aria-hidden="true">
                <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="2">
                  <circle cx="8" cy="8" r="7.5" />
                  <path d="M8 5V9M8 11H8.01" />
                </svg>
              </span>
              <span>{reportOutput.reason}</span>
              {onGenerateReports && !branchPickerOpen && <button className="btn btn-primary btn-sm" type="button" onClick={() => setBranchPickerOpen(true)} disabled={generatingReports}>
                Choose Branch & Generate Cards
              </button>}
            </div>
          )}
          {onGenerateReports && branchPickerOpen && (
            <div className="report-branch-picker">
              <label htmlFor="report-branch">Select branch for student cards</label>
              <span className="report-branch-template-hint">
                {result.grade_label} report template will be used for the selected branch.
              </span>
              <select
                id="report-branch"
                value={selectedBranch}
                onChange={(event) => setSelectedBranch(event.target.value)}
                disabled={generatingReports || branches.length === 0}
              >
                {branches.map((branch) => <option key={branch.value} value={branch.value}>{branch.label}</option>)}
              </select>
              <label htmlFor="reviewed-scoring-workbook">Upload the scoring workbook you downloaded and reviewed (.xlsm)</label>
              <input
                id="reviewed-scoring-workbook"
                type="file"
                accept=".xlsm,application/vnd.ms-excel.sheet.macroEnabled.12"
                onChange={(event) => {
                  const file = event.currentTarget.files?.[0] || null
                  setReviewedScoringWorkbook(file && file.name.toLowerCase().endsWith('.xlsm') ? file : null)
                  event.currentTarget.value = ''
                }}
                disabled={generatingReports}
              />
              <span className="report-branch-template-hint">
                {reviewedScoringWorkbook ? `Selected: ${reviewedScoringWorkbook.name}. Card values come from this workbook. If saved formula results are missing, the system recalculates its existing formulas in a temporary copy; the uploaded workbook is unchanged.` : 'Download and select the scoring workbook (.xlsm) to generate cards from its saved results.'}
              </span>
              <label htmlFor="attendance-workbook">Attendance workbook (.xlsx, optional)</label>
              <input
                id="attendance-workbook"
                type="file"
                accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                onChange={(event) => {
                  const file = event.currentTarget.files?.[0] || null
                  setAttendanceWorkbook(file && file.name.toLowerCase().endsWith('.xlsx') ? file : null)
                  event.currentTarget.value = ''
                }}
                disabled={generatingReports}
              />
              <span className="report-branch-template-hint">
                {attendanceWorkbook ? `Selected: ${attendanceWorkbook.name}. Student attendance will be matched by ID, then name.` : 'Without an attendance file, the card uses attendance from the scoring workbook.'}
              </span>
              {branches.length === 0 && <span>No report-card branches are configured for this grade.</span>}
              <div className="report-branch-actions">
                <button type="button" className="btn btn-secondary btn-sm" onClick={() => setBranchPickerOpen(false)} disabled={generatingReports}>Cancel</button>
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  onClick={() => reviewedScoringWorkbook && onGenerateReports(selectedBranch, reviewedScoringWorkbook, attendanceWorkbook)}
                  disabled={generatingReports || !selectedBranch || !reviewedScoringWorkbook}
                >
                  {generatingReports ? 'Generating Student Cards…' : `Generate for ${selectedBranch || 'branch'}`}
                </button>
              </div>
            </div>
          )}
        </CardBody>

        {result.warnings.length > 0 && (
          <details className="warnings-section">
            <summary>Warnings & Notes ({result.warnings.length})</summary>
            <ul className="warnings-list">
              {result.warnings.map((warning, i) => (
                <li key={i}>{warning}</li>
              ))}
            </ul>
          </details>
        )}
      </Card>
    </section>
  )
}
