import {
  AlignmentType,
  Document,
  LineRuleType,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  BorderStyle,
  WidthType,
} from 'docx'
import type { Product } from '../types/product'

const PAGE_HEIGHT_TWIPS = 16838
const OFFER_LABEL = 'POR: R$\u00a0'

export const POSTER_CONFIG = {
  fontFamily: 'Komika Axis',
  background: 'FFFFFF',
  page: {
    width: 11906,
    height: PAGE_HEIGHT_TWIPS,
    marginPercent: {
      top: 25,
      right: 10,
      bottom: 15,
      left: 10,
    },
  },
  fontSizePercent: {
    productName: 5.5,
    tablePrice: 5.7,
    offerLabel: 4.9,
    offerAmount: 9.5,
    clubMessage: 3.5,
  },
  spacingPercent: {
    productNameAfter: 4.5,
    tablePriceAfter: 2,
    offerAfter: 1.5,
  },
  nameSizeSteps: {
    initial: 5.5,
    minimum: 3,
    fallbackMinimum: 1.5,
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

type ProductNameParts = {
  name: string
  measure?: string
}

function splitFinalMeasure(name: string): ProductNameParts {
  const match = /(?:^|[ \t]+)((?:\d+(?:[.,]\d+)?[ \t]*)?(?:kg|g|ml|l|und|un))$/i.exec(name)
  if (!match || match.index === 0) {
    return { name }
  }

  const productName = name.slice(0, match.index).trimEnd()
  if (!productName) {
    return { name }
  }

  return {
    name: productName,
    measure: match[1].trim().replace(/[ \t]+/g, ' '),
  }
}

function createPosterParagraph(
  children: TextRun[],
  lineSizePercent: number,
  spacingAfterPercent = 0,
  keepNext = false,
  pageBreakBefore = false,
): Paragraph {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    keepLines: true,
    keepNext,
    pageBreakBefore,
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
  const fallbackMinNameSize = POSTER_CONFIG.nameSizeSteps.fallbackMinimum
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
  const offerLabelWidth = textWidth(
    OFFER_LABEL,
    POSTER_CONFIG.fontSizePercent.offerLabel,
  )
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
  const nameParts = splitFinalMeasure(product.name.toUpperCase())
  const fitsOnPage = () => {
    const offerLineWidth = offerLabelWidth
      + textWidth(offerAmount, sizes.offerAmount)

    return (
      offerLineWidth <= availableWidth
      && (
        (nameParts.measure
          ? paragraphHeight(
              textWidth(nameParts.name, sizes.productName, 0.72),
              sizes.productName,
              0,
            )
            + paragraphHeight(
              textWidth(nameParts.measure, sizes.productName, 0.72),
              sizes.productName,
              POSTER_CONFIG.spacingPercent.productNameAfter,
            )
          : paragraphHeight(
              textWidth(nameParts.name, sizes.productName, 0.72),
              sizes.productName,
              POSTER_CONFIG.spacingPercent.productNameAfter,
            ))
        + paragraphHeight(
          textWidth(`DE: ${product.tablePrice}`, sizes.tablePrice),
          sizes.tablePrice,
          POSTER_CONFIG.spacingPercent.tablePriceAfter,
        )
        + paragraphHeight(
          offerLineWidth,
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

  // 1º: faz o valor da oferta caber na largura
  while (
    offerLabelWidth + textWidth(offerAmount, sizes.offerAmount) > availableWidth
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

  while (!fitsOnPage() && sizes.productName > fallbackMinNameSize) {
    sizes.productName = Math.max(
      fallbackMinNameSize,
      Math.round((sizes.productName - step) * 10) / 10,
    )
  }

  return {
    ...sizes,
    fits: fitsOnPage(),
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
  const children: Table[] = []

  products.forEach((product, index) => {
    const offerAmount = product.offerPrice.replace(/^R\$\s*/, '')
    const nameParts = splitFinalMeasure(product.name.toUpperCase())
    const fontSizes = getPosterFontSizes(product, offerAmount)
    if (
      !fontSizes.fits
      || fontSizes.productName < POSTER_CONFIG.nameSizeSteps.minimum
    ) {
      minimumNameWarnings.push(
        `Nome longo reduzido ao tamanho mínimo: ${product.name}.`,
      )
    }

    const paragraphs = [
      createPosterParagraph(
        [createTextRun(nameParts.name, fontSizes.productName)],
        fontSizes.productName,
        nameParts.measure ? 0 : POSTER_CONFIG.spacingPercent.productNameAfter,
        true,
        index > 0,
      ),
    ]

    if (nameParts.measure) {
      paragraphs.push(
        createPosterParagraph(
          [createTextRun(nameParts.measure, fontSizes.productName)],
          fontSizes.productName,
          POSTER_CONFIG.spacingPercent.productNameAfter,
          true,
        ),
      )
    }

    paragraphs.push(
      createPosterParagraph(
        [createTextRun(`DE: ${product.tablePrice}`, fontSizes.tablePrice)],
        fontSizes.tablePrice,
        POSTER_CONFIG.spacingPercent.tablePriceAfter,
        true,
      ),
      createPosterParagraph(
        [
          createTextRun(OFFER_LABEL, fontSizes.offerLabel),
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

    const contentWidth = POSTER_CONFIG.page.width
      - Math.round(
        POSTER_CONFIG.page.width
        * (POSTER_CONFIG.page.marginPercent.left + POSTER_CONFIG.page.marginPercent.right)
        / 100,
      )
    const noBorder = { style: BorderStyle.NIL }
    children.push(
      new Table({
        width: { size: contentWidth, type: WidthType.DXA },
        columnWidths: [contentWidth],
        margins: { top: 0, bottom: 0, left: 0, right: 0 },
        borders: {
          top: noBorder,
          bottom: noBorder,
          left: noBorder,
          right: noBorder,
          insideHorizontal: noBorder,
          insideVertical: noBorder,
        },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: contentWidth, type: WidthType.DXA },
                margins: { top: 0, bottom: 0, left: 0, right: 0 },
                borders: {
                  top: noBorder,
                  bottom: noBorder,
                  left: noBorder,
                  right: noBorder,
                },
                children: paragraphs,
              }),
            ],
          }),
        ],
      }),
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
