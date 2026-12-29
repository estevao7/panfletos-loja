# Panfletos Loja

🔗 **Acesse a aplicação:** https://estevao7.github.io/panfletos-loja/


Aplicação web para ler uma planilha Excel de produtos em promoção e gerar cartazes em Word. A planilha é processada no navegador; o projeto não envia os dados dos produtos a um servidor.

## Tecnologias utilizadas

**Linguagem**

- [TypeScript](https://www.typescriptlang.org/): linguagem principal do projeto.

**Interface**

- [React 19](https://react.dev/): construção dos componentes da tela.
- [Tailwind CSS 4](https://tailwindcss.com/): estilização.

**Bibliotecas**

- [ExcelJS](https://github.com/exceljs/exceljs): leitura da planilha `.xlsx`.
- [docx](https://docx.js.org/): geração dos cartazes em Word.

**Ferramentas**

- [Vite](https://vite.dev/): servidor de desenvolvimento e build.
- [Vitest](https://vitest.dev/): testes.
- [Oxlint](https://oxc.rs/): análise do código.
- [GitHub Actions](https://docs.github.com/actions) e [GitHub Pages](https://pages.github.com/): publicação da aplicação.

## Funcionalidades

- Lê arquivos `.xlsx` e identifica as colunas pelo cabeçalho, mesmo que estejam em outra ordem.
- Mostra uma prévia dos produtos e informa linhas incompletas.
- Formata os preços no padrão brasileiro.
- Gera um documento `.docx` com um cartaz A4 por produto, mantendo a ordem da planilha.
- Reduz automaticamente a fonte do nome de produtos longos e informa quando um nome atinge o tamanho mínimo.

> **Limitação atual:** a interface apresenta a opção “Um arquivo por produto”, mas a geração ainda baixa apenas um `.docx` com todos os produtos. A exportação individual em `.zip` está pendente.

## Requisitos

- Node.js 20 ou superior e npm.
- Navegador atualizado, como Google Chrome ou Microsoft Edge.
- Para visualizar os cartazes com a tipografia prevista, a fonte **Komika Axis** deve estar instalada no computador que abrir o documento. O arquivo `.docx` referencia a fonte, mas não a inclui.

## Como executar

Na raiz do projeto, instale as dependências e inicie o servidor local:

```bash
npm install
npm run dev
```

Abra no navegador o endereço local informado pelo Vite.

## Formato da planilha

Selecione uma planilha `.xlsx` com uma linha de cabeçalho e estas colunas:

| Informação | Cabeçalho aceito |
| --- | --- |
| Nome do produto | `Produto`, `NOME_PRODUTO` ou `NOME_PROUTO` |
| Preço de tabela | `Preço de tabela` ou `PREÇO TABELA` |
| Preço de oferta | `Preço de oferta` ou `PREÇO CLUBE` |

Os cabeçalhos não diferenciam maiúsculas de minúsculas; acentos, espaços repetidos e sublinhados também são normalizados. As colunas podem estar em qualquer ordem.

Preços podem estar como números ou texto, por exemplo `37,99` ou `R$ 37,99`. Linhas totalmente vazias são ignoradas. Produtos sem nome ou preço válido não aparecem na prévia de produtos prontos e são informados como avisos.

## Gerar cartazes

1. Clique em **Escolher planilha** e selecione o arquivo `.xlsx`.
2. Confira os produtos e os avisos na prévia.
3. Clique em **Gerar cartazes**.
4. Abra o arquivo `.docx` baixado e confira o resultado antes de imprimir.

O documento gerado contém uma página A4 por produto. Os cartazes usam texto centralizado, em negrito, a fonte Komika Axis e a mensagem sublinhada `NO CLUBE FORTALI`.

## Ajustar o layout dos cartazes

As opções visuais ficam centralizadas em `POSTER_CONFIG` em [`src/domain/poster.ts`](./src/domain/poster.ts):

- `page.marginPercent.top`: margem superior e posição vertical do conteúdo.
- `fontSizePercent.clubMessage`: tamanho da mensagem do clube.
- `spacingPercent.offerAfter`: espaço entre o preço de oferta e a mensagem do clube.
- `nameSizeSteps.initial`: tamanho inicial do nome do produto. Nomes longos podem ser reduzidos automaticamente até os limites configurados em `minimum` e `fallbackMinimum`.

Depois de alterar o layout, gere um documento de teste e confira a paginação e a aparência no Word ou LibreOffice.

## Comandos disponíveis

| Comando | Descrição |
| --- | --- |
| `npm run dev` | Inicia o servidor de desenvolvimento. |
| `npm run build` | Executa a verificação TypeScript e cria o build de produção em `dist`. |
| `npm run preview` | Serve localmente o build de produção. |
| `npm run test` | Executa os testes com Vitest. |
| `npm run lint` | Analisa o código com Oxlint. |

## Estrutura do projeto

```text
src/
  components/  Componentes da interface
  domain/      Leitura da planilha, geração de cartazes e testes
  types/       Tipos compartilhados
  App.tsx      Fluxo principal da aplicação
docs/          Requisitos e tarefas do projeto
public/        Recursos estáticos
.github/
  workflows/   Publicação no GitHub Pages
```

## Publicação

O projeto gera arquivos estáticos e está configurado para publicar no GitHub Pages pelo workflow [deploy-pages.yml](./.github/workflows/deploy-pages.yml). O workflow executa quando há um push para a branch `main` ou quando é iniciado manualmente no GitHub Actions.

O caminho-base do site está definido como `/panfletos-loja/` em [`vite.config.ts`](./vite.config.ts). Se o nome do repositório mudar, revise essa configuração e a configuração do GitHub Pages.
