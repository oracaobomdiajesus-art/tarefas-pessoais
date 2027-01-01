# 📚 Biblioteca de Tarefas

Mesmo modelo do Tarefas de Casa: o **site** (`index.html`) fica no Cloudflare e conversa com a
**planilha Google** pelo Apps Script (`apps-script/Code.gs`).

Planilha: **Biblioteca de Tarefas Pessoais** (abas Tarefas, Compras, Rotina, Doces, Pesquisas, Gastos, Listas).

## 1. Apps Script (na planilha)
1. Abra a planilha → **Extensões → Apps Script**.
2. Cole `apps-script/Code.gs` no **Código.gs** e `apps-script/appsscript.json` no manifesto
   (⚙️ Configurações do projeto → "Mostrar arquivo appsscript.json"). Salve.
3. Recarregue a planilha → menu **📚 Biblioteca → Definir senha do site** (autorize: Avançado → Acessar).
4. **Implantar → Nova implantação → App da Web**: executar como **Eu**, acesso **Qualquer pessoa**.
5. Copie o link que termina em **/exec**.

## 2. Site (Cloudflare)
1. No `index.html`, procure `var API_URL = '';` e cole o link /exec entre as aspas.
   (Se esquecer, o site pergunta o link na primeira vez e guarda no celular.)
2. Cloudflare → **Workers e Pages → Criar → Pages → Conectar ao Git** → escolha `tarefas-pessoais`.
   Configuração de build: nenhuma (framework "Nenhum", comando vazio, pasta de saída `/`).
3. Depois de publicado, copie o endereço `...pages.dev`, cole em `SITE_URL` no Code.gs e salve.
   Assim o link /exec antigo leva direto para o site.

## Atualizar
- O jeito principal de abrir o site é o próprio link **/exec**: o script busca o `index.html` mais novo
  do GitHub a cada abertura. Mudança no site não precisa de nada.
- Cloudflare (opcional): só atualiza se o projeto estiver ligado ao Git.
- Script: cole o Code.gs novo → **Implantar → Gerenciar implantações → ✏️ → Nova versão → Implantar**.
  Não use "Nova implantação" (muda o link /exec).

## Como usar
- Abas: ✅ Tarefas · 🛒 Compras · 🌿 Rotina · 🍫 Doces · 🔎 Pesquisas · 💰 Gastos.
- ○ marca feito (na Rotina, "feito hoje"). Toque no item para editar, excluir ou criar **+ Subtarefa**.
- **Legenda** = código curto (D, C, S...), pode ter vários. **Categoria** = palavra inteira, uma só. **Tags** = palavras inteiras, podem ser várias.
- **Responsável** = quem faz. **Pessoa** = de quem é ou sobre quem é (uma ou mais). O campo aparece quando a coluna Pessoa existe na planilha.
- Legendas, categorias, tags, pessoas e status ficam na aba **Listas** da planilha.
- O site também abre a planilha no formato antigo (colunas Tags e Categorias) e salva nela do mesmo jeito.
- Perdeu o celular? **📚 Biblioteca → Desconectar todos os celulares**.

Senhas de bancos e contas não vão para a planilha nem para o site.
