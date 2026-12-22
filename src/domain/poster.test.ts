import JSZip from 'jszip'
import { Packer } from 'docx'
import { describe, expect, it } from 'vitest'
import { createProductPosterDocument } from './poster'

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
      '<w:pgSz w:w="5670" w:h="7938" w:orient="portrait"/>',
    )
    expect(documentXml).toContain(
      '<w:pgMar w:top="1191" w:right="851" w:bottom="1905" w:left="851" w:header="0" w:footer="0" w:gutter="0"/>',
    )
    expect(documentXml).toContain('<w:background w:color="FFFFFF"/>')
    expect(documentXml).toContain('<w:keepLines/>')
    expect(documentXml).toContain('<w:keepNext/>')
    expect(documentXml).toContain(
      '<w:spacing w:after="556" w:line="456" w:lineRule="exact"/>',
    )
    expect(documentXml).toContain('<w:sz w:val="39"/>')
    expect(documentXml).toContain('<w:sz w:val="75"/>')
    expect(documentXml).not.toContain('<w:br/>')
    expect(documentXml).not.toContain('<w:spacing w:val=')
  })
})
