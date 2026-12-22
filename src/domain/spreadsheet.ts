import ExcelJS from 'exceljs'
import type { Product } from './product'

export type SpreadsheetWarning = {
  row: number
  message: string
}

export type SpreadsheetResult = {
  products: Product[]
  warnings: SpreadsheetWarning[]
}

const HEADER_ALIASES = {
  name: {
    label: 'Produto',
    aliases: ['Produto', 'NOME_PRODUTO'],
  },
  tablePrice: {
    label: 'Preço de tabela',
    aliases: ['Preço de tabela', 'PREÇO TABELA'],
  },
  offerPrice: {
    label: 'Preço de oferta',
    aliases: ['Preço de oferta', 'PREÇO CLUBE'],
  },
} as const

export function normalizeHeader(text: string): string {
  return text
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/_/g, ' ')
    .replace(/\s+/g, ' ')
}

export function normalizePrice(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return value
  }

  if (typeof value !== 'string') {
    return null
  }

  const normalized = value
    .trim()
    .replace(/\s/g, '')
    .replace('R$', '')
    .replace(/\./g, '')
    .replace(',', '.')

  if (normalized === '') {
    return null
  }

  const number = Number(normalized)
  return Number.isFinite(number) ? number : null
}

export function formatBrazilianPrice(value: unknown): string | null {
  const number = normalizePrice(value)
  if (number === null) {
    return null
  }

  return new Intl.NumberFormat('pt-BR', {
    style: 'currency',
    currency: 'BRL',
  }).format(number).replace('\u00a0', ' ')
}

function getCellText(value: unknown): string {
  if (typeof value === 'string') {
    return value.trim()
  }

  if (typeof value === 'number') {
    return String(value)
  }

  if (value && typeof value === 'object' && 'text' in value) {
    const text = (value as { text?: unknown }).text
    return typeof text === 'string' ? text.trim() : ''
  }

  return ''
}

export function parseProductsWorksheet(
  worksheet: ExcelJS.Worksheet,
): SpreadsheetResult {
  const headerRow = worksheet.getRow(1)
  const headerIndexes = new Map<string, number>()

  headerRow.eachCell((cell, columnNumber) => {
    const header = normalizeHeader(getCellText(cell.value))

    for (const [field, config] of Object.entries(HEADER_ALIASES)) {
      const matches = config.aliases.some(
        (alias) => normalizeHeader(alias) === header,
      )
      if (matches) {
        headerIndexes.set(field, columnNumber)
        break
      }
    }
  })

  const missingHeaders = Object.entries(HEADER_ALIASES)
    .filter(([field]) => !headerIndexes.has(field))
    .map(([, config]) => config.label)

  if (missingHeaders.length > 0) {
    const message = missingHeaders.length > 1
      ? `A planilha não tem as colunas exigidas: ${missingHeaders.join(', ')}.`
      : `A planilha não tem a coluna exigida: ${missingHeaders[0]}.`
    throw new Error(message)
  }

  const products: Product[] = []
  const warnings: SpreadsheetWarning[] = []

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) {
      return
    }

    const nameValue = row.getCell(headerIndexes.get('name')!).value
    const tableValue = row.getCell(headerIndexes.get('tablePrice')!).value
    const offerValue = row.getCell(headerIndexes.get('offerPrice')!).value
    const name = getCellText(nameValue)
    const tablePrice = formatBrazilianPrice(tableValue)
    const offerPrice = formatBrazilianPrice(offerValue)

    const isEmptyRow = name === '' && tablePrice === null && offerPrice === null
    if (isEmptyRow) {
      return
    }

    const missing: string[] = []
    if (name === '') {
      missing.push('nome do produto')
    }
    if (tablePrice === null) {
      missing.push('preço de tabela')
    }
    if (offerPrice === null) {
      missing.push('preço de oferta')
    }

    if (missing.length > 0) {
      warnings.push({
        row: rowNumber,
        message: `Linha ${rowNumber}: falta ${missing.join(', ')}.`,
      })
      return
    }

    products.push({
      name: name.toUpperCase(),
      tablePrice: tablePrice!,
      offerPrice: offerPrice!,
    })
  })

  return { products, warnings }
}

export async function readSpreadsheet(file: File): Promise<SpreadsheetResult> {
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    throw new Error('Escolha um arquivo Excel no formato .xlsx.')
  }

  const workbook = new ExcelJS.Workbook()

  try {
    await workbook.xlsx.load(await file.arrayBuffer())
  } catch {
    throw new Error('Não foi possível abrir esta planilha. Verifique se o arquivo .xlsx está válido.')
  }

  const worksheet = workbook.worksheets[0]
  if (!worksheet) {
    throw new Error('A planilha não contém nenhuma aba com produtos.')
  }

  return parseProductsWorksheet(worksheet)
}
