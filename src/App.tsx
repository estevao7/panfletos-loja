import { useState } from 'react'
import { Header } from './components/Header'
import { SpreadsheetPicker } from './components/SpreadsheetPicker'
import { PreviewTable } from './components/PreviewTable'
import { OutputMode } from './components/OutputMode'
import { Feedback } from './components/Feedback'
import type { Product } from './types/product'
import type { SpreadsheetWarning } from './types/spreadsheet'
import type { OutputFormat } from './types/components'
import { readSpreadsheet } from './domain/spreadsheet'
import { downloadPostersDocument } from './domain/poster'

export function App() {
  const [products, setProducts] = useState<Product[]>([])
  const [outputFormat, setOutputFormat] = useState<OutputFormat>('single')
  const [isGenerating, setIsGenerating] = useState(false)
  const [isReading, setIsReading] = useState(false)
  const [fileName, setFileName] = useState('')
  const [feedback, setFeedback] = useState<string>('')
  const [warnings, setWarnings] = useState<SpreadsheetWarning[]>([])
  const [nameWarnings, setNameWarnings] = useState<string[]>([])

  const handleFileSelected = async (file: File) => {
    if (isReading) {
      return
    }

    setIsReading(true)
    setFileName(file.name)
    setProducts([])
    setWarnings([])
    setNameWarnings([])
    setFeedback('')

    try {
      const result = await readSpreadsheet(file)
      setProducts(result.products)
      setWarnings(result.warnings)
      setNameWarnings([])
      setFeedback(
        result.products.length > 0
          ? `${result.products.length} produto${result.products.length === 1 ? '' : 's'} válido${result.products.length === 1 ? '' : 's'} pronto${result.products.length === 1 ? '' : 's'} para geração.`
          : '',
      )
    } catch (error) {
      setFeedback(error instanceof Error ? error.message : 'Não foi possível ler a planilha.')
      setProducts([])
      setWarnings([])
      setNameWarnings([])
    } finally {
      setIsReading(false)
    }
  }

  const handleGenerate = async () => {
    if (isGenerating || products.length === 0) {
      return
    }

    setIsGenerating(true)
    setFeedback('')
    setNameWarnings([])

    try {
      const result = await downloadPostersDocument(products, fileName)
      setNameWarnings(result.minimumNameWarnings)
      setFeedback(
        `${products.length} cartaz${products.length === 1 ? '' : 'es'} gerado${products.length === 1 ? '' : 's'} e baixado${products.length === 1 ? '' : 's'}.`,
      )
    } catch {
      setFeedback('Não foi possível gerar o cartaz. Tente novamente.')
    } finally {
      setIsGenerating(false)
    }
  }

  return (
    <div className="min-h-screen bg-slate-100 px-4 py-6 text-slate-900 sm:px-6 sm:py-10">
      <main className="mx-auto w-full max-w-5xl">
        <Header />

        <section className="mt-6 overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
          <div className="border-b border-slate-200 p-5 sm:p-7">
            <SpreadsheetPicker
              fileName={fileName}
              isReading={isReading}
              onFileSelected={handleFileSelected}
            />
          </div>

          <div className="p-5 sm:p-7">
            <PreviewTable products={products} />

            <div className="mt-6 grid gap-6 border-t border-slate-200 pt-6 lg:grid-cols-[1fr_auto] lg:items-end">
              <OutputMode value={outputFormat} onChange={setOutputFormat} />

              <button
                type="button"
                onClick={handleGenerate}
                disabled={isGenerating || products.length === 0}
                className="min-h-12 w-full rounded-lg bg-emerald-700 px-6 py-3 font-bold text-white transition hover:bg-emerald-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-emerald-700 disabled:cursor-not-allowed disabled:bg-slate-300 lg:w-auto"
              >
                {isGenerating ? 'Gerando cartazes...' : 'Gerar cartazes'}
              </button>
            </div>

            <Feedback
              message={feedback}
              hasProducts={products.length > 0}
              warnings={[
                ...warnings.map((warning) => warning.message),
                ...nameWarnings,
              ]}
            />
          </div>
        </section>
      </main>
    </div>
  )
}

