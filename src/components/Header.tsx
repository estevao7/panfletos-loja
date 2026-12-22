export function Header() {
  return (
    <header className="flex items-center justify-between rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm sm:px-7">
      <h1 className="text-xl font-black tracking-wide text-emerald-800 sm:text-2xl">
        PANFLETOS LOJA
      </h1>
      <div
        aria-label="Espaço reservado para logo futura"
        className="flex h-14 w-14 items-center justify-center rounded-lg border-2 border-dashed border-slate-300 text-xs text-slate-400"
      >
        Logo
      </div>
    </header>
  )
}
