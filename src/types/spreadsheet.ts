import type { Product } from './product'

export type SpreadsheetWarning = {
  row: number
  message: string
}

export type SpreadsheetResult = {
  products: Product[]
  warnings: SpreadsheetWarning[]
}
