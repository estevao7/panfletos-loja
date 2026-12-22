type OutputFormat = 'single' | 'separate'

type OutputModeProps = {
  value: OutputFormat
  onChange: (value: OutputFormat) => void
}

export function OutputMode({ value, onChange }: OutputModeProps) {
  return (
    <fieldset>
      <legend className="mb-3 font-bold text-slate-800">Formato da saída</legend>
      <div className="space-y-3">
        <label className="flex min-h-11 cursor-pointer items-center gap-3 rounded-lg border border-slate-200 px-4 py-2">
          <input
            type="radio"
            name="output-format"
            value="single"
            checked={value === 'single'}
            onChange={() => onChange('single')}
            className="h-4 w-4 accent-emerald-700"
          />
          <span>Um arquivo com todos os produtos</span>
        </label>
        <label className="flex min-h-11 cursor-pointer items-center gap-3 rounded-lg border border-slate-200 px-4 py-2">
          <input
            type="radio"
            name="output-format"
            value="separate"
            checked={value === 'separate'}
            onChange={() => onChange('separate')}
            className="h-4 w-4 accent-emerald-700"
          />
          <span>Um arquivo por produto</span>
        </label>
      </div>
    </fieldset>
  )
}
