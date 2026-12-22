import type { Product } from './product'

export type OutputFormat = 'single' | 'separate'

export type FeedbackProps = {
  message: string
  hasProducts: boolean
  warnings?: string[]
}

export type OutputModeProps = {
  value: OutputFormat
  onChange: (value: OutputFormat) => void
}

export type PreviewTableProps = {
  products: Product[]
}

export type SpreadsheetPickerProps = {
  fileName: string
  isReading: boolean
  onFileSelected: (file: File) => void
}
