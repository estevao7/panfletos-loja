import type { Product } from '../domain/product'

type PreviewTableProps = {
  products: Product[]
}

export function PreviewTable({ products }: PreviewTableProps) {
  if (products.length === 0) {
    return (
      <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50 px-5 py-10 text-center">
        <h2 className="font-bold text-slate-700">Prévia vazia</h2>
        <p className="mt-2 text-sm text-slate-500">
          Escolha uma planilha para visualizar os produtos.
        </p>
      </div>
    )
  }

  return (
    <div>
      <h2 className="mb-3 text-lg font-bold text-slate-800">Prévia dos produtos</h2>
      <div className="overflow-x-auto rounded-xl border border-slate-200">
        <table className="w-full min-w-[620px] border-collapse text-left">
          <thead className="bg-slate-100">
            <tr>
              <th scope="col" className="px-4 py-3 text-sm font-bold text-slate-700">
                Produto
              </th>
              <th scope="col" className="px-4 py-3 text-sm font-bold text-slate-700">
                Preço de tabela
              </th>
              <th scope="col" className="px-4 py-3 text-sm font-bold text-slate-700">
                Preço de oferta
              </th>
            </tr>
          </thead>
          <tbody>
            {products.map((product) => (
              <tr key={`${product.name}-${product.offerPrice}`} className="border-t border-slate-200">
                <td className="px-4 py-3 font-semibold">{product.name.toUpperCase()}</td>
                <td className="px-4 py-3">{product.tablePrice}</td>
                <td className="px-4 py-3 font-bold text-emerald-800">{product.offerPrice}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  )
}
