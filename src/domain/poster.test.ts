import JSZip from 'jszip'
import { Packer } from 'docx'
import { describe, expect, it } from 'vitest'
import {
  createPostersDocument,
  createProductPosterDocument,
  getOutputDocumentFileName,
  getPosterFontSizes,
} from './poster'

describe('gerador de cartaz', () => {
  it('gera um documento Word válido com o produto formatado', async () => {
    const document = createProductPosterDocument({
      name: 'LOMBINHO BOV CONG FRIBOI KG',
      tablePrice: 'R$ 39,87',
      offerPrice: '33,90',
    })
    const archive = await JSZip.loadAsync(await Packer.toBuffer(document))
    const documentXml = await archive.file('word/document.xml')?.async('string')

    expect(documentXml).toBeDefined()
    expect(documentXml).toContain('LOMBINHO BOV CONG FRIBOI KG')
    expect(documentXml).toContain('DE: R$ 39,87')
    expect(documentXml).toContain('POR: R$ ')
    expect(documentXml).toContain('33,90')
    expect(documentXml).toContain('NO CLUBE FORTALI')
    expect(documentXml).toContain('Komika Axis')
    expect(documentXml).toContain('<w:jc w:val="center"/>')
    expect(documentXml).toContain('<w:b/>')
    expect(documentXml).toContain('<w:u w:val="single"/>')
    expect(documentXml).toContain(
      '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>',
    )
    expect(documentXml).toContain(
      '<w:pgMar w:top="2526" w:right="1786" w:bottom="3368" w:left="1786" w:header="0" w:footer="0" w:gutter="0"/>',
    )
    expect(documentXml).toContain('<w:background w:color="FFFFFF"/>')
    expect(documentXml).toContain('<w:keepLines/>')
    expect(documentXml).toContain('<w:keepNext/>')
    expect(documentXml).toContain(
      '<w:spacing w:after="1179" w:line="1179" w:lineRule="exact"/>',
    )
    expect(documentXml).toContain('<w:sz w:val="84"/>')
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

    expect(documentXml).toBeDefined()
    expect(documentXml).toContain(shortName)
    expect(documentXml).toContain(longName)
    expect(documentXml).toContain('<w:pageBreakBefore/>')
    expect(documentXml?.indexOf(shortName)).toBeLessThan(
      documentXml?.indexOf(longName) ?? -1,
    )
  })

  it('reduz nomes longos por degraus e avisa quando atingem o mínimo', () => {
    const product = {
      name: 'PRODUTO COM UM NOME EXCESSIVAMENTE LONGO QUE PRECISA SER REDUZIDO AO MINIMO PARA CABER NA UNICA PAGINA DESTE CARTAZ SEM ESTOURAR A ALTURA OU A LARGURA DISPONIVEIS NO DOCUMENTO E AINDA CONTINUA SENDO UM TESTE REALISTA PARA A LISTA DE NOMES MAIS EXTENSOS',
      tablePrice: 'R$ 39,87',
      offerPrice: 'R$ 33,90',
    }
    const sizes = getPosterFontSizes(product, '33,90')
    const result = createPostersDocument([product])

    expect(sizes.productName).toBeLessThan(5)
    expect(sizes.productName).toBeGreaterThanOrEqual(3)
    expect(sizes.fits).toBe(false)
    expect(result.minimumNameWarnings).toHaveLength(1)
  })

  it('mantém o preço e a mensagem do clube juntos para nomes longos', async () => {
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
      paragraph.includes('POR: R$ '),
    )
    const offerAmountIndex = paragraphs.findIndex(paragraph =>
      paragraph.includes('34,99'),
    )
    const clubMessageIndex = paragraphs.findIndex(paragraph =>
      paragraph.includes('NO CLUBE FORTALI'),
    )

    expect(sizes.fits).toBe(true)
    expect(result.minimumNameWarnings).toHaveLength(0)
    expect(offerAmountIndex).toBe(offerLabelIndex + 1)
    expect(clubMessageIndex).toBe(offerAmountIndex + 1)
    expect(paragraphs[offerLabelIndex]).toContain('<w:keepNext/>')
    expect(paragraphs[offerAmountIndex]).toContain('<w:keepNext/>')
  })

  it('preserva campanha e data no nome do documento', () => {
    expect(getOutputDocumentFileName('panificação-30.11.xlsx'))
      .toBe('panificação-30.11.docx')
    expect(getOutputDocumentFileName('churrasco_loja_30-11.xlsx'))
      .toBe('churrasco_loja_30-11.docx')
  })
})
