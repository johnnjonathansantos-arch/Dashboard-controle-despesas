# Como conectar o Dashboard ao Google Sheets

Tempo estimado: **10 minutos**. Você só faz isso uma vez por navegador.

---

## Atualização só da tela: aba Estatísticas (sem mexer no Apps Script)

Esta atualização é **só do dashboard**: criou a aba **Estatísticas**
(total por dono, resumo do mês, orçamentos, receitas/saldo/previsão,
fatura, vencimentos e gráficos — tudo que ficava na aba inicial, que
agora fica limpa só com o formulário, os filtros e a lista) e ajustou
o layout para monitor, notebook e celular.

Para publicar, suba **apenas** estes arquivos onde o dashboard já está
hospedado (ex.: GitHub Pages): `index.html`, `script.js`, `style.css`
e `sw.js`. Depois recarregue com **Ctrl+Shift+R**. **Não** precisa
colar código no Apps Script nem criar nova implantação — o backend e a
integração com o Google Sheets continuam exatamente como estão.

---

## Já usa o sistema? Atualizar para esta versão

A integração continua exatamente a mesma: dashboard → Apps Script →
sua planilha do Google Sheets como banco de dados, mesmas abas e mesmos
dados. As abas e colunas novas (Receitas, Modelos, Cartoes, Historico e
as colunas de cartão/comprovante/divisão em Despesas) são criadas
automaticamente na primeira vez que o sistema roda. Nada de migração manual.

1. Abra a planilha → **Extensões** → **Apps Script**
2. Apague o código antigo e cole o novo `codigo-google-apps-script.js`
3. Salve (Ctrl+S)
4. **Implantar** → **Gerenciar implantações** → no lápis ✏️ da implantação
   atual, em **Versão** escolha **Nova versão** e clique em **Implantar**.
   Editando a implantação existente, a **URL continua a mesma** — não
   precisa colar URL de novo no dashboard.
   - Só crie uma implantação nova (URL nova) se a antiga tiver vazado.
     Nesse caso, arquive a antiga e cole a URL nova no dashboard.
5. Publique os arquivos novos do dashboard (index.html, script.js,
   style.css, sw.js) onde ele já está hospedado (ex.: GitHub Pages) e
   recarregue a página (Ctrl+Shift+R se o navegador segurar a versão antiga).
6. Faça login de novo se o sistema pedir. Despesas, usuários e senhas
   continuam valendo.

### Autorizações novas que o Google pode pedir

Esta versão usa três recursos novos do Apps Script, e na primeira
utilização o Google pode pedir autorização extra para a sua conta:

- **Google Drive** — para salvar comprovantes na pasta
  "Web finance - Comprovantes" (criada automaticamente, privada).
- **Envio de e-mail** — para os lembretes de vencimento.
- **Gatilhos** — para rodar o lembrete todo dia às 8h.

Se aparecer a tela de autorização, clique em **Autorizar acesso** e siga
os passos (se aparecer "Google não verificou este app", clique em
**Avançado** → **Acessar (nome do projeto)**). É o seu próprio script,
na sua própria planilha.

### Ativar os lembretes de vencimento por e-mail

1. Entre como administrador → **Configurações** →
   **Lembretes de vencimento por e-mail**
2. Informe o e-mail que deve receber os avisos e clique em **Salvar e-mail**
3. Clique em **Ativar lembretes diários** (uma vez só)

Pronto: todo dia às 8h o sistema envia um e-mail com as contas vencendo
em até 3 dias e as vencidas, no máximo uma vez por dia. Se o botão não
funcionar, alternativa manual: no editor do Apps Script, selecione a
função `configurarLembretes` e clique em **Executar** uma vez.

### Comprovantes

Ao anexar uma foto/PDF (até 5 MB) numa despesa, o arquivo vai para a
pasta **"Web finance - Comprovantes"** no Google Drive da conta dona da
planilha. O arquivo **não** é tornado público: o link guardado na despesa
só abre para quem já tem acesso àquele Drive. Se outra pessoa do sistema
precisar ver os comprovantes, compartilhe a pasta com ela no Drive.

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
- *Receitas* — entradas cadastradas (salário etc.), para o saldo do mês
- *Modelos* — modelos rápidos de despesa
- *Cartoes* — cartões com dia de fechamento e vencimento (fatura por ciclo)
- *Historico* — quem criou/editou/apagou/restaurou cada despesa e receita

Orçamentos por categoria, regras de auto-categorização e o e-mail dos
lembretes ficam na aba *Config*, junto das outras configurações.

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
