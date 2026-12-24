import JSZip from 'jszip'
import { Packer } from 'docx'
import { describe, expect, it } from 'vitest'
import {
  createPostersDocument,
  createProductPosterDocument,
  getOutputDocumentFileName,
  getPosterFontSizes,
} from './poster'

function getParagraphTexts(documentXml: string | undefined): string[] {
  const paragraphs = documentXml?.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) ?? []

  return paragraphs.map((paragraph) => (
    paragraph.match(/<w:t(?:\s[^>]*)?>[\s\S]*?<\/w:t>/g) ?? []
  ).map((textRun) => textRun.replace(/<[^>]+>/g, '')).join(''))
}

describe('gerador de cartaz', () => {
  it('gera um documento Word válido com o produto formatado', async () => {
    const product = {
      name: 'LOMBINHO BOV CONG FRIBOI KG',
      tablePrice: 'R$ 39,87',
      offerPrice: '33,90',
    }
    const document = createProductPosterDocument(product)
    const archive = await JSZip.loadAsync(await Packer.toBuffer(document))
    const documentXml = await archive.file('word/document.xml')?.async('string')
    const paragraphTexts = getParagraphTexts(documentXml)
    const productNameSize = getPosterFontSizes(product, '33,90').productName
    const productNameWordSize = Math.round(16838 * productNameSize / 1000)

    expect(documentXml).toBeDefined()
    expect(paragraphTexts).toContain('LOMBINHO BOV CONG FRIBOI')
    expect(paragraphTexts).toContain('KG')
    expect(paragraphTexts).toContain('DE: R$ 39,87')
    expect(paragraphTexts).toContain('POR: R$\u00a033,90')
    expect(paragraphTexts).toContain('NO CLUBE FORTALI')
    expect(documentXml).toContain('Komika Axis')
    expect(documentXml).toContain('<w:jc w:val="center"/>')
    expect(documentXml).toContain('<w:b/>')
    expect(documentXml).toContain('<w:u w:val="single"/>')
    expect(documentXml).toContain(
      '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>',
    )
    expect(documentXml).toContain(
      '<w:pgMar w:top="4210" w:right="1191" w:bottom="3368" w:left="1191" w:header="0" w:footer="0" w:gutter="0"/>',
    )
    expect(documentXml).toContain('<w:background w:color="FFFFFF"/>')
    expect(documentXml).toContain('<w:keepLines/>')
    expect(documentXml).toContain('<w:keepNext/>')
    expect(documentXml).toContain('<w:cantSplit/>')
    expect(documentXml).toContain(`<w:sz w:val="${productNameWordSize}"/>`)
    expect(documentXml).toContain('<w:sz w:val="160"/>')
    expect(documentXml).not.toContain('<w:br/>')
    expect(documentXml).not.toContain('<w:spacing w:val=')
  })

  it('gera todos os produtos em um único documento, na ordem e com páginas separadas', async () => {
    const shortName = 'ARROZ 5KG'
    const longName = 'PRODUTO COM UM NOME EXCESSIVAMENTE LONGO PARA TESTE DE REDUCAO E QUEBRA DE PAGINA'
    const result = createPostersDocument([
      {
        name: shortName,
        tablePrice: 'R$ 39,87',
        offerPrice: 'R$ 33,90',
      },
      {
        name: longName,
        tablePrice: 'R$ 199,99',
        offerPrice: 'R$ 149,90',
      },
    ])
    const archive = await JSZip.loadAsync(await Packer.toBuffer(result.document))
    const documentXml = await archive.file('word/document.xml')?.async('string')
    const paragraphTexts = getParagraphTexts(documentXml)

    expect(documentXml).toBeDefined()
    expect(paragraphTexts.join(' ')).toContain(shortName)
    expect(paragraphTexts.join(' ')).toContain(longName)
    expect(documentXml).toContain('<w:pageBreakBefore/>')
    expect(paragraphTexts.join(' ').indexOf(shortName)).toBeLessThan(
      paragraphTexts.join(' ').indexOf(longName),
    )
  })

  it('mantém nomes muito longos em uma página e avisa ao reduzir mais a fonte', () => {
    const product = {
      name: 'PRODUTO COM UM NOME EXCESSIVAMENTE LONGO QUE PRECISA SER REDUZIDO AO MINIMO PARA CABER NA UNICA PAGINA DESTE CARTAZ SEM ESTOURAR A ALTURA OU A LARGURA DISPONIVEIS NO DOCUMENTO E AINDA CONTINUA SENDO UM TESTE REALISTA PARA A LISTA DE NOMES MAIS EXTENSOS',
      tablePrice: 'R$ 39,87',
      offerPrice: 'R$ 33,90',
    }
    const sizes = getPosterFontSizes(product, '33,90')
    const result = createPostersDocument([product])

    expect(sizes.productName).toBeLessThan(5)
    expect(sizes.productName).toBeGreaterThanOrEqual(1.5)
    expect(sizes.productName).toBeLessThan(3)
    expect(sizes.fits).toBe(true)
    expect(result.minimumNameWarnings).toHaveLength(1)
  })

  it('mantém POR e o valor na mesma linha para nomes longos', async () => {
    const product = {
      name: 'MARC FOLHADA BLOCO RESF AMALIA 2KG COM DESCRICAO COMPLEMENTAR PARA TESTE DE CARTAZ',
      tablePrice: 'R$ 39,99',
      offerPrice: '34,99',
    }
    const sizes = getPosterFontSizes(product, '34,99')
    const result = createPostersDocument([product])
    const archive = await JSZip.loadAsync(await Packer.toBuffer(result.document))
    const documentXml = await archive.file('word/document.xml')?.async('string')
    const paragraphs = documentXml?.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g) ?? []
    const offerLabelIndex = paragraphs.findIndex(paragraph =>
      paragraph.includes('POR: R$'),
    )
    const offerAmountIndex = paragraphs.findIndex(paragraph =>
      paragraph.includes('34,99'),
    )
    const clubMessageIndex = paragraphs.findIndex(paragraph =>
      paragraph.includes('NO CLUBE FORTALI'),
    )

    expect(sizes.fits).toBe(true)
    expect(sizes.productName).toBeGreaterThan(3)
    expect(result.minimumNameWarnings).toHaveLength(0)
    expect(offerAmountIndex).toBe(offerLabelIndex)
    expect(clubMessageIndex).toBe(offerAmountIndex + 1)
    expect(paragraphs[offerLabelIndex]).toContain('<w:keepNext/>')
    expect(paragraphs[offerLabelIndex]).toContain('POR: R$')
    expect(paragraphs[offerLabelIndex]).toContain('34,99')
  })

  it('coloca a gramatura em uma linha própria no final do nome', async () => {
    const products = [
      'ARROZ 5 KG',
      'LEITE 700g',
      'AZEITE 1,2kg',
      'SUCO 500ml',
      'CORACAO DE FRANGO CONG LAR 700G',
      'FARINHA KG',
      'REFRIGERANTE 3L',
    ]
      .map((name) => ({
        name,
        tablePrice: 'R$ 39,99',
        offerPrice: 'R$ 34,99',
      }))
    const result = createPostersDocument(products)
    const archive = await JSZip.loadAsync(await Packer.toBuffer(result.document))
    const documentXml = await archive.file('word/document.xml')?.async('string')
    const paragraphTexts = getParagraphTexts(documentXml)
    const expectedNameLines = [
      ['ARROZ', '5 KG'],
      ['LEITE', '700G'],
      ['AZEITE', '1,2KG'],
      ['SUCO', '500ML'],
      ['CORACAO DE FRANGO CONG LAR', '700G'],
      ['FARINHA', 'KG'],
      ['REFRIGERANTE', '3L'],
    ]

    for (const [name, measure] of expectedNameLines) {
      const nameIndex = paragraphTexts.indexOf(name)
      expect(nameIndex).toBeGreaterThanOrEqual(0)
      expect(paragraphTexts[nameIndex + 1]).toBe(measure)
    }
    expect(documentXml?.match(/<w:cantSplit\/>/g)).toHaveLength(products.length)
  })

  it('preserva campanha e data no nome do documento', () => {
    expect(getOutputDocumentFileName('panificação-30.11.xlsx'))
      .toBe('panificação-30.11.docx')
    expect(getOutputDocumentFileName('churrasco_loja_30-11.xlsx'))
      .toBe('churrasco_loja_30-11.docx')
  })
})
