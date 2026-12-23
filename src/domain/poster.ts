import {
  AlignmentType,
  Document,
  LineRuleType,
  PageBreak,
  Packer,
  Paragraph,
  TextRun,
  UnderlineType,
} from 'docx'
import type { Product } from '../types/product'

const PAGE_HEIGHT_TWIPS = 16838

export const POSTER_CONFIG = {
  fontFamily: 'Komika Axis',
  background: 'FFFFFF',
  page: {
    width: 11906,
    height: PAGE_HEIGHT_TWIPS,
    marginPercent: {
      top: 15,
      right: 15,
      bottom: 20,
      left: 15,
    },
  },
  fontSizePercent: {
    productName: 5,
    tablePrice: 5.7,
    offerLabel: 4.9,
    offerAmount: 9.5,
    clubMessage: 3.5,
  },
  spacingPercent: {
    productNameAfter: 7,
    tablePriceAfter: 2,
    offerAfter: 1.5,
  },
  nameSizeSteps: {
    initial: 5,
    minimum: 3,
    step: 0.1,
  },
  lineHeight: 1.4,
} as const

function pageHeightPercent(value: number): number {
  return Math.round((PAGE_HEIGHT_TWIPS * value) / 100)
}

function fontSize(value: number): number {
  return Math.round((PAGE_HEIGHT_TWIPS * value) / 1000)
}

function createTextRun(
  text: string,
  sizePercent: number,
  underline = false,
): TextRun {
  return new TextRun({
    text,
    font: POSTER_CONFIG.fontFamily,
    size: fontSize(sizePercent),
    bold: true,
    ...(underline ? { underline: { type: UnderlineType.SINGLE } } : {}),
  })
}

function createPosterParagraph(
  children: TextRun[],
  lineSizePercent: number,
  spacingAfterPercent = 0,
  keepNext = false,
): Paragraph {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    keepLines: true,
    keepNext,
    spacing: {
      after: pageHeightPercent(spacingAfterPercent),
      line: Math.round(
        PAGE_HEIGHT_TWIPS * lineSizePercent / 100 * POSTER_CONFIG.lineHeight,
      ),
      lineRule: LineRuleType.EXACT,
    },
    children,
  })
}

export function getPosterFontSizes(product: Product, offerAmount: string) {
  const sizes: Record<keyof typeof POSTER_CONFIG.fontSizePercent, number> = {
    ...POSTER_CONFIG.fontSizePercent,
    productName: POSTER_CONFIG.nameSizeSteps.initial,
  }
  const minNameSize = POSTER_CONFIG.nameSizeSteps.minimum
  const step = POSTER_CONFIG.nameSizeSteps.step
  const { marginPercent } = POSTER_CONFIG.page
  const availableHeight = PAGE_HEIGHT_TWIPS
    - pageHeightPercent(marginPercent.top + marginPercent.bottom + 2)
  const availableWidth = POSTER_CONFIG.page.width
    - Math.round(POSTER_CONFIG.page.width * (marginPercent.left + marginPercent.right) / 100)

  const textWidth = (
    text: string,
    sizePercent: number,
    averageCharacterWidth = 0.55,
  ) => text.length * fontSize(sizePercent) * 10 * averageCharacterWidth
  const paragraphHeight = (
    width: number,
    sizePercent: number,
    spacingAfterPercent: number,
  ) => {
    const lines = Math.max(1, Math.ceil(width / availableWidth))
    const lineHeight = Math.round(
      PAGE_HEIGHT_TWIPS * sizePercent / 100 * POSTER_CONFIG.lineHeight,
    )
    return lines * lineHeight + pageHeightPercent(spacingAfterPercent)
  }
  const fitsOnPage = () => {
    const offerWidth = textWidth('POR: R$ ', POSTER_CONFIG.fontSizePercent.offerLabel)
      + textWidth(offerAmount, sizes.offerAmount)

    return (
      offerWidth <= availableWidth
      && (
        paragraphHeight(
          textWidth(product.name.toUpperCase(), sizes.productName, 0.72),
          sizes.productName,
          POSTER_CONFIG.spacingPercent.productNameAfter,
        )
        + paragraphHeight(
          textWidth(`DE: ${product.tablePrice}`, sizes.tablePrice),
          sizes.tablePrice,
          POSTER_CONFIG.spacingPercent.tablePriceAfter,
        )
        + paragraphHeight(
          offerWidth,
          sizes.offerAmount,
          POSTER_CONFIG.spacingPercent.offerAfter,
        )
        + paragraphHeight(
          textWidth('NO CLUBE FORTALI', sizes.clubMessage),
          sizes.clubMessage,
          0,
        )
        <= availableHeight
      )
    )
  }

  // 1º: faz a linha "POR:" caber na largura
  while (
    textWidth('POR: R$ ', sizes.offerLabel) + textWidth(offerAmount, sizes.offerAmount) > availableWidth
    && sizes.offerAmount > sizes.offerLabel
  ) {
    sizes.offerAmount = Math.round((sizes.offerAmount - step) * 10) / 10
  }

  // 2º: faz o cartaz caber na altura, reduzindo só o nome
  while (!fitsOnPage() && sizes.productName > minNameSize) {
    sizes.productName = Math.max(
      minNameSize,
      Math.round((sizes.productName - step) * 10) / 10,
    )
  }
    const offerWidth = textWidth('POR: R$ ', sizes.offerLabel)
    + textWidth(offerAmount, sizes.offerAmount)

  return {
    ...sizes,
    fits: fitsOnPage() && offerWidth <= availableWidth,
  }
}


export function createProductPosterDocument(product: Product): Document {
  return createPostersDocument([product]).document
}

export async function downloadProductPoster(product: Product): Promise<void> {
  const blob = await Packer.toBlob(createProductPosterDocument(product))
  downloadBlob(blob, 'panfleto-exemplo.docx')
}

export type PostersGenerationResult = {
  document: Document
  minimumNameWarnings: string[]
}

export function createPostersDocument(products: Product[]): PostersGenerationResult {
  const minimumNameWarnings: string[] = []
  const children: Paragraph[] = []

  products.forEach((product, index) => {
    if (index > 0) {
      children.push(new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 },
      }))
    }

    const offerAmount = product.offerPrice.replace(/^R\$\s*/, '')
    const fontSizes = getPosterFontSizes(product, offerAmount)
    if (!fontSizes.fits) {
      minimumNameWarnings.push(
        `Nome longo reduzido ao tamanho mínimo: ${product.name}.`,
      )
    }

    children.push(
      createPosterParagraph(
        [createTextRun(product.name.toUpperCase(), fontSizes.productName)],
        fontSizes.productName,
        POSTER_CONFIG.spacingPercent.productNameAfter,
        true,
      ),
      createPosterParagraph(
        [createTextRun(`DE: ${product.tablePrice}`, fontSizes.tablePrice)],
        fontSizes.tablePrice,
        POSTER_CONFIG.spacingPercent.tablePriceAfter,
        true,
      ),
      createPosterParagraph(
        [
          createTextRun('POR: R$ ', POSTER_CONFIG.fontSizePercent.offerLabel),
          createTextRun(offerAmount, fontSizes.offerAmount),
        ],
        fontSizes.offerAmount,
        POSTER_CONFIG.spacingPercent.offerAfter,
        true,
      ),
      createPosterParagraph(
        [createTextRun('NO CLUBE FORTALI', fontSizes.clubMessage, true)],
        fontSizes.clubMessage,
      ),
    )
  })

  const { marginPercent } = POSTER_CONFIG.page
  const document = new Document({
    background: { color: POSTER_CONFIG.background },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: POSTER_CONFIG.page.width,
              height: POSTER_CONFIG.page.height,
            },
            margin: {
              top: pageHeightPercent(marginPercent.top),
              right: Math.round(POSTER_CONFIG.page.width * marginPercent.right / 100),
              bottom: pageHeightPercent(marginPercent.bottom),
              left: Math.round(POSTER_CONFIG.page.width * marginPercent.left / 100),
              header: 0,
              footer: 0,
              gutter: 0,
            },
          },
        },
        children,
      },
    ],
  })

  return { document, minimumNameWarnings }
}

export function getOutputDocumentFileName(spreadsheetFileName: string): string {
  const stem = spreadsheetFileName
    .replace(/\.xlsx$/i, '')
    .replace(/[\\/:*?"<>|]/g, '-')
    .replace(/[.\s]+$/g, '')
    .trim()

  return `${stem || 'cartazes'}.docx`
}

export async function downloadPostersDocument(
  products: Product[],
  spreadsheetFileName: string,
): Promise<PostersGenerationResult> {
  const result = createPostersDocument(products)
  const blob = await Packer.toBlob(result.document)
  downloadBlob(blob, getOutputDocumentFileName(spreadsheetFileName))
  return result
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')

  link.href = url
  link.download = fileName
  document.body.appendChild(link)
  link.click()
  link.remove()
  window.setTimeout(() => URL.revokeObjectURL(url), 1000)
}
