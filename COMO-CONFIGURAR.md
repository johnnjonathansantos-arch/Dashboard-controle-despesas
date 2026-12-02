# Como conectar o Dashboard ao Google Sheets

Tempo estimado: **10 minutos**. Você só faz isso uma vez.

---

## Passo 1 — Criar a planilha no Google

1. Acesse [sheets.google.com](https://sheets.google.com)
2. Clique em **"+ Em branco"** para criar uma planilha nova
3. Dê um nome para ela (ex: *Controle de Despesas*)

---

## Passo 2 — Abrir o editor de scripts

1. No menu superior da planilha, clique em **Extensões**
2. Clique em **Apps Script**
3. Uma nova aba vai abrir com um editor de código

---

## Passo 3 — Colar o código

1. No editor que abriu, **apague todo o conteúdo** que já está lá
2. Abra o arquivo **`codigo-google-apps-script.js`** (está na mesma pasta do dashboard)
3. Copie todo o conteúdo desse arquivo
4. Cole no editor do Apps Script
5. Clique no ícone de **💾 salvar** (ou Ctrl+S)

---

## Passo 4 — Publicar como Web App

1. Clique no botão **"Implantar"** (canto superior direito)
2. Clique em **"Nova implantação"**
3. Clique na engrenagem ⚙️ ao lado de "Tipo" e escolha **"App da Web"**
4. Preencha assim:
   - **Descrição:** `Controle de Despesas`
   - **Executar como:** `Eu (seu e-mail)`
   - **Quem tem acesso:** `Qualquer pessoa`
5. Clique em **"Implantar"**
6. Se pedir autorização, clique em **"Autorizar acesso"** e siga os passos
   - Se aparecer "Google não verificou este app", clique em **"Avançado"** → **"Acessar (nome do projeto)"**
7. Copie a **URL** que aparecer — ela se parece com:
   ```
   https://script.google.com/macros/s/XXXXXXXXXXXXXXXXXX/exec
   ```

---

## Passo 5 — Colar a URL no Dashboard

1. Abra o arquivo **`index.html`** do dashboard no navegador
2. Na tela de login, vai aparecer um campo **"URL do Google Sheets"**
3. Cole a URL copiada no passo anterior
4. Clique em **"Salvar URL"**
5. Pronto! A partir daí, todos os dados ficam salvos na planilha

---

## Dúvidas frequentes

**Os dados ficam visíveis na planilha?**
Sim. Abra a planilha no Google Sheets a qualquer hora e verá todas as abas:
- *Despesas* — cada linha é uma despesa
- *Usuarios* — usuários cadastrados
- *Config* — configurações do sistema

**Posso usar em outro computador ou celular?**
Sim. Qualquer dispositivo que abrir o `index.html` e tiver a URL configurada acessa os mesmos dados.

**E se eu quiser trocar a planilha?**
Na tela de login, clique em "Alterar URL" e cole a nova URL.

**A URL precisa ser mantida em segredo?**
Sim. Quem tiver a URL consegue acessar os dados. Não compartilhe publicamente.
