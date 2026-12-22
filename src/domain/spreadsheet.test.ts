import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import {
  formatBrazilianPrice,
  normalizeHeader,
  parseProductsWorksheet,
} from './spreadsheet'

function createWorksheet(values: unknown[][]) {
  const workbook = new ExcelJS.Workbook()
  const worksheet = workbook.addWorksheet('Produtos')
  values.forEach((row) => worksheet.addRow(row))
  return worksheet
}

describe('leitora de planilha', () => {
  it('encontra cabeçalhos em qualquer ordem', () => {
    const worksheet = createWorksheet([
      ['Preço de oferta', 'Cód', 'Produto', 'Preço de tabela'],
      [27.99, 10, 'Arroz', 32.9],
    ])

    expect(parseProductsWorksheet(worksheet).products).toEqual([
      {
        name: 'ARROZ',
        tablePrice: 'R$ 32,90',
        offerPrice: 'R$ 27,99',
      },
    ])
  })

  it('aceita os apelidos usados pela planilha real', () => {
    const worksheet = createWorksheet([
      ['NOME_PRODUTO', 'PREÇO TABELA', 'PREÇO CLUBE'],
      ['Arroz', 32.9, 27.99],
    ])

    expect(parseProductsWorksheet(worksheet).products).toEqual([
      {
        name: 'ARROZ',
        tablePrice: 'R$ 32,90',
        offerPrice: 'R$ 27,99',
      },
    ])
  })

  it('normaliza maiúsculas, acentos, sublinhados e espaços', () => {
    expect(normalizeHeader('  Preço  Clube  ')).toBe('preco clube')
    expect(normalizeHeader('preco_clube')).toBe('preco clube')
    expect(normalizeHeader('PREÇO CLUBE')).toBe('preco clube')
  })

  it('aceita variações nos nomes dos cabeçalhos', () => {
    const worksheet = createWorksheet([
      ['nome_produto', 'Preço Clube', 'PreÇo Tabela'],
      ['Feijão', 7.99, 9.49],
    ])

    expect(parseProductsWorksheet(worksheet).products).toEqual([
      {
        name: 'FEIJÃO',
        tablePrice: 'R$ 9,49',
        offerPrice: 'R$ 7,99',
      },
    ])
  })

  it('ignora linhas totalmente vazias', () => {
    const worksheet = createWorksheet([
      ['Produto', 'Preço de tabela', 'Preço de oferta'],
      ['Feijão', '9,49', '7,99'],
      [null, null, null],
    ])

    expect(parseProductsWorksheet(worksheet).products).toHaveLength(1)
  })

  it('normaliza preços em texto e número', () => {
    expect(formatBrazilianPrice('37,99')).toBe('R$ 37,99')
    expect(formatBrazilianPrice('R$ 37,99')).toBe('R$ 37,99')
    expect(formatBrazilianPrice(37.99)).toBe('R$ 37,99')
  })

  it('avisa sobre linhas inválidas sem impedir linhas válidas', () => {
    const worksheet = createWorksheet([
      ['Produto', 'Preço de tabela', 'Preço de oferta'],
      ['ARROZ', '32,90', '27,99'],
      ['SEM TABELA', null, '7,99'],
      [null, '10,00', '8,00'],
    ])

    const result = parseProductsWorksheet(worksheet)
    expect(result.products).toHaveLength(1)
    expect(result.warnings).toHaveLength(2)
    expect(result.warnings[0].row).toBe(3)
    expect(result.warnings[0].message).toContain('preço de tabela')
    expect(result.warnings[1].message).toContain('nome do produto')
  })

  it('rejeita planilhas sem os cabeçalhos exigidos', () => {
    const worksheet = createWorksheet([
      ['Produto', 'Preço'],
      ['Arroz', 32.9],
    ])

    expect(() => parseProductsWorksheet(worksheet)).toThrow(
      'A planilha não tem as colunas exigidas',
    )
  })

  it('informa o label correto quando falta uma coluna', () => {
    const worksheet = createWorksheet([
      ['NOME_PRODUTO', 'PREÇO TABELA'],
      ['Arroz', 32.9],
    ])

    expect(() => parseProductsWorksheet(worksheet)).toThrow(
      'A planilha não tem a coluna exigida: Preço de oferta.',
    )
  })
})
