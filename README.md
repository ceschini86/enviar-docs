# Enviar documento

Página estática que envia um arquivo para uma pasta do OneDrive pessoal e aplica um nome padronizado. O usuário escolhe a pessoa e o tipo de documento, e a página calcula a pasta e o nome a partir de `regras.json`. Também dá para navegar pelas pastas e escolher o destino à mão.

A página fala direto com a Microsoft Graph pelo navegador. Não há servidor, e o arquivo vai do navegador para o OneDrive.

## Arquivos

- `index.html`, `app.js`: a interface.
- `config.js`: o `clientId` do app registrado e o caminho de `regras.json` dentro do OneDrive.
- `vendor/msal-browser.min.js`: biblioteca de login da Microsoft, versão 4.30.0.
- `regras.exemplo.json`: modelo de regras. O `regras.json` real fica no OneDrive e não entra no git.

## Configuração (uma vez)

1. Entre em <https://entra.microsoft.com> ou <https://portal.azure.com> com a conta Microsoft dona do OneDrive.
2. Abra **App registrations** e clique em **New registration**.
   - Name: `Enviar documento`.
   - Supported account types: **Personal Microsoft accounts only**.
   - Redirect URI: plataforma **Single-page application (SPA)**, endereço `https://<usuario>.github.io/enviar-docs/`.
3. Copie o **Application (client) ID** e cole em `config.js`, no campo `clientId`.
4. Em **Authentication**, adicione também `http://localhost:8080/` como Redirect URI de SPA, se quiser testar localmente.
5. Em **API permissions**, confira que `Microsoft Graph > Files.ReadWrite` (delegated) está na lista. Se não estiver, adicione.

O `clientId` não é segredo. Sem login na conta dona, ele não dá acesso a nada.

## Regras

`regras.json` tem duas listas:

- `pessoas`: id, nome exibido e pasta base no OneDrive.
- `tipos`: cada tipo tem `pasta`, `arquivo` e `campos`.
  - `pasta` é relativa à pasta base da pessoa. Ela pode começar com `/` para ser absoluta, ou ser um objeto `{ "id-da-pessoa": "...", "*": "..." }` com uma pasta por pessoa.
  - `arquivo` é o nome sem extensão. A extensão vem do arquivo enviado.
  - `campos` pode ter `mes` (gera `{ano}` e `{mes}`), `ano` e `descricao`.
  - `{campo}` insere o valor. `{-campo}` insere `-valor` só quando o campo foi preenchido, e por isso deixa o campo opcional.
  - `pessoas` limita o tipo a algumas pessoas. `["*"]` vale para todas.

Quando já existe um arquivo com o mesmo nome, a página salva como `nome-2`, `nome-3` e assim por diante. Ela nunca sobrescreve.

## Teste local

```sh
npx http-server -p 8080 -c-1
```
