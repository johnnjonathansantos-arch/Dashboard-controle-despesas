# Como conectar o Dashboard ao Google Sheets

Tempo estimado: **10 minutos**. Você só faz isso uma vez por navegador.

---

## Já usa o sistema? Atualização de segurança

Se você já tem a planilha funcionando, não precisa criar outra:

1. Abra a planilha → **Extensões** → **Apps Script**
2. Apague o código antigo e cole o novo `codigo-google-apps-script.js`
3. Salve e crie uma **nova implantação** como App da Web (passo 4 abaixo).
   Isso gera uma **URL nova** — use essa, porque a URL antiga estava escrita
   no código-fonte antigo e deve ser considerada exposta.
4. Arquive a implantação antiga em **Implantar** → **Gerenciar implantações**
   para a URL antiga parar de funcionar.
5. Abra o dashboard atualizado, cole a URL nova quando ele pedir e faça
   login de novo. Suas despesas e usuários continuam na planilha, e as
   senhas atuais continuam valendo (o hash é atualizado no primeiro login).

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

> "Qualquer pessoa" aqui significa que qualquer pessoa pode *chamar* o
> script, mas agora ele exige login e confere as permissões no servidor
> antes de entregar ou alterar qualquer dado.

---

## Passo 5 — Colar a URL no Dashboard

1. Abra o arquivo **`index.html`** do dashboard no navegador
2. Na tela **"Conectar ao Google Sheets"**, cole a URL copiada no passo anterior
3. Clique em **"Salvar e conectar"**
4. A URL fica salva **só neste navegador**. Em outro aparelho, cole a URL
   de novo na primeira vez que abrir o dashboard.
5. No primeiro acesso, crie o usuário administrador com uma senha de pelo
   menos **8 caracteres** — ou importe um backup, se já tiver um.

Para trocar a URL depois: entre como administrador → **Configurações** →
**Alterar URL**.

---

## Dúvidas frequentes

**Os dados ficam visíveis na planilha?**
Sim. Abra a planilha no Google Sheets a qualquer hora e verá as abas:
- *Despesas* — cada linha é uma despesa
- *Usuarios* — usuários cadastrados (senhas ficam como hash, nunca em texto)
- *Config* — configurações do sistema
- *Sessoes* — sessões de login ativas (só o hash do token, com validade de 7 dias)
- *Recorrentes* — despesas que se repetem todo mês (geradas ao abrir o sistema)

Colunas novas (categoria, vencimento etc.) são criadas automaticamente na
aba *Despesas* na primeira vez que o sistema roda. Nada precisa ser migrado
na mão, e a integração continua sendo a mesma planilha.

**Posso usar em outro computador ou celular?**
Sim. Abra o `index.html`, cole a URL do Web App na primeira vez e faça login.

**Dá para instalar como aplicativo (PWA)?**
Sim, se os arquivos estiverem hospedados em um endereço `https://` (ou
`localhost`): o navegador oferece "Instalar app" / "Adicionar à tela
inicial". Abrindo o `index.html` direto do arquivo, funciona normal, mas
sem instalação. Os dados continuam vindo da planilha do mesmo jeito.

**A URL precisa ser mantida em segredo?**
Trate a URL como informação privada: sem login ela não entrega dados, mas
não há motivo para divulgá-la. Nunca cole a URL dentro do código-fonte.

**E o arquivo de backup?**
Guarde com cuidado: ele contém os hashes das senhas e todas as despesas.
Só administradores conseguem exportar ou importar backup pelo sistema.

**Esqueci a senha do administrador. E agora?**
Um outro administrador pode redefinir sua senha em Configurações. Se não
houver outro administrador, o dono da planilha pode apagar a linha do
usuário na aba *Usuarios* — mas aí o sistema volta a pedir um primeiro
acesso apenas se não restar nenhum usuário. Faça backup antes.
