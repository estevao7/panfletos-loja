import {
  AlignmentType,
  Document,
  LineRuleType,
  Packer,
  Paragraph,
  TextRun,
  UnderlineType,
} from 'docx'
import type { Product } from '../types/product'

const PAGE_HEIGHT_TWIPS = 7938

export const POSTER_CONFIG = {
  fontFamily: 'Komika Axis',
  background: 'FFFFFF',
  page: {
    width: 5670,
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

function getPosterFontSizes(product: Product, offerAmount: string) {
  const sizes: Record<keyof typeof POSTER_CONFIG.fontSizePercent, number> = {
    ...POSTER_CONFIG.fontSizePercent,
  }
  const minNameSize = 3
  const step = 0.1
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
  return sizes
}

export function createProductPosterDocument(product: Product): Document {
  const offerAmount = product.offerPrice.replace(/^R\$\s*/, '')
  const { marginPercent } = POSTER_CONFIG.page
  const fontSizes = getPosterFontSizes(product, offerAmount)

  return new Document({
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
        children: [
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
            [
              createTextRun(
                'NO CLUBE FORTALI',
                fontSizes.clubMessage,
                true,
              ),
            ],
            fontSizes.clubMessage,
          ),
        ],
      },
    ],
  })
}

export async function downloadProductPoster(product: Product): Promise<void> {
  const blob = await Packer.toBlob(createProductPosterDocument(product))
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')

  link.href = url
  link.download = 'panfleto-exemplo.docx'
  document.body.appendChild(link)
  link.click()
  link.remove()
  window.setTimeout(() => URL.revokeObjectURL(url), 1000)
}
