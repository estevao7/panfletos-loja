type FeedbackProps = {
  message: string
  hasProducts: boolean
  warnings?: string[]
}

export function Feedback({ message, hasProducts, warnings = [] }: FeedbackProps) {
  if (!hasProducts) {
    return (
      <div role="status" className="mt-5 rounded-lg border border-amber-200 bg-amber-50 px-4 py-3 text-sm text-amber-900">
        {message || 'Nenhum produto válido está pronto para geração.'}
        {warnings.length > 0 && (
          <ul className="mt-2 list-disc pl-5">
            {warnings.map((warning) => (
              <li key={warning}>{warning}</li>
            ))}
          </ul>
        )}
      </div>
    )
  }

  if (message) {
    return (
      <div role="status" className="mt-5 rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm font-semibold text-emerald-900">
        {message}
        {warnings.length > 0 && (
          <ul className="mt-2 list-disc pl-5 font-normal">
            {warnings.map((warning) => (
              <li key={warning}>{warning}</li>
            ))}
          </ul>
        )}
      </div>
    )
  }

  return null
}
