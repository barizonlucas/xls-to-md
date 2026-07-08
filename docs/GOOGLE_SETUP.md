# Configuração do Google Cloud Platform

> **Objetivo:** habilitar o acesso à Google Sheets API pelo `xls-to-md` via OAuth 2.0, gerando o arquivo `credentials.json` necessário para autenticação.

**Tempo estimado:** 10 a 15 minutos  
**Pré-requisito:** uma conta Google ativa com acesso ao [Google Cloud Console](https://console.cloud.google.com/).

---

## Sumário

1. [Criar um novo projeto no Google Cloud](#1-criar-um-novo-projeto-no-google-cloud)
2. [Habilitar a Google Sheets API](#2-habilitar-a-google-sheets-api)
3. [Configurar a Tela de Consentimento OAuth](#3-configurar-a-tela-de-consentimento-oauth)
4. [Criar as credenciais OAuth 2.0](#4-criar-as-credenciais-oauth-20)
5. [Baixar e instalar o credentials.json](#5-baixar-e-instalar-o-credentialsjson)

---

## 1. Criar um novo projeto no Google Cloud

1. Acesse o [Google Cloud Console](https://console.cloud.google.com/).
2. No topo da tela, clique no **seletor de projetos** (ao lado do logo "Google Cloud").
3. Na janela que se abre, clique em **Novo projeto** (canto superior direito).
4. Preencha os campos:
   - **Nome do projeto:** `xls-to-md` (ou outro nome descritivo)
   - **Local:** deixe como *Sem organização* (a menos que sua conta faça parte de uma organização corporativa)
5. Clique em **Criar** e aguarde a criação (alguns segundos).
6. Certifique-se de que o novo projeto está selecionado no seletor antes de prosseguir.

> [!TIP]
> Use um projeto dedicado para esta integração. Isso facilita o gerenciamento de cotas, o isolamento de credenciais e a exclusão do acesso quando ele não for mais necessário.

---

## 2. Habilitar a Google Sheets API

1. No menu lateral esquerdo, navegue até **APIs e Serviços → Biblioteca**.
2. No campo de busca, pesquise por `Google Sheets API`.
3. Clique no resultado **Google Sheets API** (publicado por *Google Enterprise API*).
4. Clique no botão **Habilitar**.
5. Aguarde alguns segundos até a API ser habilitada. A página irá redirecionar para o painel da API.

> [!NOTE]
> Somente a **Google Sheets API** é necessária para este projeto. A Google Drive API **não** é necessária, pois o acesso é feito diretamente pelo ID da planilha.

---

## 3. Configurar a Tela de Consentimento OAuth

A Tela de Consentimento OAuth é o que o usuário vê quando autoriza o acesso pelo navegador na primeira vez que roda o script.

1. No menu lateral, vá para **APIs e Serviços → Tela de Consentimento OAuth**.
2. Em **Tipo de usuário**, selecione **Externo**.

   > [!IMPORTANT]
   > Selecione **Externo** mesmo que você seja o único usuário. O tipo *Interno* exige que sua conta faça parte de um Google Workspace (G Suite). Para contas `@gmail.com` padrão, apenas *Externo* é disponibilizado.

3. Clique em **Criar**.

### Preencher as informações do aplicativo

Na seção **Informações do aplicativo**, preencha:

| Campo | Valor sugerido |
|---|---|
| Nome do aplicativo | `xls-to-md Converter` |
| E-mail de suporte do usuário | seu e-mail |
| Informações de contato do desenvolvedor | seu e-mail |

Os demais campos (logotipo, links de política) são opcionais para uso em *Teste*.

4. Clique em **Salvar e continuar**.

### Adicionar escopos

1. Na seção **Escopos**, clique em **Adicionar ou remover escopos**.
2. No painel lateral, localize e marque o escopo:

   ```
   .../auth/spreadsheets.readonly
   ```

   > [!TIP]
   > Use o campo de busca e pesquise por `spreadsheets` para encontrá-lo rapidamente. O escopo completo é `https://www.googleapis.com/auth/spreadsheets.readonly`.

3. Clique em **Atualizar** para confirmar a seleção.
4. Clique em **Salvar e continuar**.

### Adicionar usuários de teste

1. Na seção **Usuários de teste**, clique em **Adicionar usuários**.
2. Adicione o **endereço de e-mail** da conta Google que irá usar o script.

   > [!IMPORTANT]
   > Enquanto o aplicativo estiver em modo *Teste* (não publicado), **apenas** os e-mails listados aqui poderão autorizar o acesso. Se você tentar autenticar com uma conta não listada, receberá um erro `access_denied`.

3. Clique em **Salvar e continuar**.
4. Revise o resumo e clique em **Voltar para o painel**.

---

## 4. Criar as credenciais OAuth 2.0

1. No menu lateral, vá para **APIs e Serviços → Credenciais**.
2. Clique em **Criar credenciais** (topo da página) e selecione **ID do cliente OAuth**.
3. Em **Tipo de aplicativo**, selecione **Aplicativo de computador** (*Desktop app*).

   > [!NOTE]
   > O tipo *Aplicativo de computador* gera um fluxo OAuth local (`localhost`) compatível com o método `InstalledAppFlow.run_local_server()` usado pelo `xls-to-md`. Outros tipos de aplicativo (Web, Android, etc.) **não** funcionarão com este script.

4. Em **Nome**, insira um nome descritivo como `xls-to-md Desktop Client`.
5. Clique em **Criar**.
6. Uma janela de confirmação exibirá o **Client ID** e o **Client Secret**. Ignore esses valores por ora — o que precisamos é do arquivo JSON.

---

## 5. Baixar e instalar o `credentials.json`

1. Na janela de confirmação, clique em **Baixar JSON**.  
   Alternativamente, na lista de credenciais, clique no ícone de **download** (⬇) na linha da credencial recém-criada.

2. Renomeie o arquivo baixado para:

   ```
   credentials.json
   ```

3. Mova o arquivo para a **raiz do projeto** `xls-to-md`:

   ```
   xls-to-md/
   ├── credentials.json      ← aqui
   ├── xls_to_md_converter.py
   ├── requirements.txt
   └── README.md
   ```

> [!CAUTION]
> **Nunca commite `credentials.json` no Git.** Este arquivo contém seu `client_secret` e, se exposto, permite que terceiros criem tokens OAuth em seu nome. Certifique-se de que seu `.gitignore` contém as seguintes entradas:
>
> ```gitignore
> credentials.json
> token.json
> ```

---

## Verificação

Execute o script pela primeira vez com um arquivo de teste:

```bash
python xls_to_md_converter.py \
    -s "https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit" \
    -o output/
```

O que esperar:

1. Um navegador abrirá automaticamente com a tela de consentimento do Google.
2. Faça login com a conta adicionada como **usuário de teste** no Passo 3.
3. Autorize o acesso clicando em **Continuar**.
4. O navegador exibirá a mensagem `The authentication flow has completed.` — pode fechá-lo.
5. O script continuará e gerará o arquivo `.md` no diretório de saída.
6. Um arquivo `token.json` será criado automaticamente na raiz do projeto. **Nas próximas execuções, o navegador não será aberto** — o token será reutilizado e renovado silenciosamente.

> [!NOTE]
> Se o token expirar (após alguns dias sem uso), o script o renovará automaticamente sem interação do usuário, desde que o `refresh_token` ainda seja válido. Se a renovação falhar (ex: a conta foi removida dos usuários de teste), basta excluir o `token.json` e executar o script novamente para refazer a autenticação.

---

## Referências

- [Google Cloud Console](https://console.cloud.google.com/)
- [Documentação da Google Sheets API v4](https://developers.google.com/sheets/api/reference/rest)
- [Guia oficial de OAuth 2.0 para aplicações desktop](https://developers.google.com/identity/protocols/oauth2/native-app)
- [Escopos da Google Sheets API](https://developers.google.com/sheets/api/scopes)
