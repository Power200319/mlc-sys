export interface Output {
  available: boolean
  download?: string
  reason?: string
  filename?: string
  count?: number
  format?: 'PDF' | 'DOCX'
  branch?: string
  teacher_comments_included?: boolean
}

export interface Subject {
  name: string
  source_subject: string
  source_period: string | null
}

export interface GradeOption {
  value: number
  label: string
}

export interface BranchOption {
  value: string
  label: string
}

export interface Result {
  job_id: string
  print_stage?: string | null
  period: string
  grade: number
  grade_label: string
  report_branches?: BranchOption[]
  print_label?: string | null
  student_count: number
  populated_students: number
  processing_seconds?: number
  subjects: Subject[]
  warnings: string[]
  outputs: {
    scoring: Output
    report_cards: Output
  }
}

export interface PrintPackage {
  value: string
  period: string
  label: string
  subtitle: string
  description: string
  requiresScoring: boolean
  icon: string
}
