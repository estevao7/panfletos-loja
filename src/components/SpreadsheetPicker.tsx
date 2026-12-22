import type { ChangeEvent } from 'react'

type SpreadsheetPickerProps = {
  fileName: string
  isReading: boolean
  onFileSelected: (file: File) => void
}

export function SpreadsheetPicker({
  fileName,
  isReading,
  onFileSelected,
}: SpreadsheetPickerProps) {
  const handleChange = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (file) {
      onFileSelected(file)
    }
  }

  return (
    <div className="flex flex-col gap-3 sm:flex-row sm:items-center">
      <label
        htmlFor="spreadsheet"
        className="inline-flex min-h-12 cursor-pointer items-center justify-center rounded-lg bg-emerald-700 px-5 py-3 text-center font-bold text-white transition hover:bg-emerald-800 focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-emerald-700"
      >
        {isReading ? 'Lendo planilha...' : 'Escolher planilha'}
      </label>
      <input
        id="spreadsheet"
        type="file"
        accept=".xlsx"
        onChange={handleChange}
        disabled={isReading}
        className="sr-only"
      />
      <p className="text-sm text-slate-500">
        {isReading ? 'Preparando os produtos...' : fileName || 'Nenhuma planilha escolhida'}
      </p>
    </div>
  )
}
