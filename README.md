# Descritor de Lotes

Gera descrições de lotes de leilão a partir de fotos, no estilo do catálogo da casa, usando o Claude.

As descrições de exemplo ficam nas planilhas da pasta `acesso/`. O robô lê todas elas e escreve cada nova descrição no mesmo padrão: artista ou marca em MAIÚSCULAS, técnica, materiais, estado e "Med.: ___ x ___ cm." para a equipe preencher.

## Requisitos

- [Node.js](https://nodejs.org) 20 ou mais novo
- Uma destas formas de acesso ao Claude:
  - **Conta do Claude (padrão):** a extensão Claude Code no VS Code, com login feito na sua conta. O uso entra na cota da assinatura.
  - **Chave da API:** defina `ANTHROPIC_API_KEY` e `MODO=api`. O uso é cobrado à parte.

## Instalação

```bash
npm install
```

## Uso

**Pela página web:** rode `npm start` (ou dê dois cliques em `iniciar.bat`) e abra http://localhost:3000. Na página você pode:

- arrastar as fotos para criar os lotes;
- gerar, editar e copiar as descrições;
- baixar tudo em Excel.

**Pelo terminal:** coloque as fotos em `fotos/` e rode `npm run robo` (ou `descrever.bat`).

- Uma foto solta conta como um lote.
- Uma subpasta conta como um lote com várias fotos, por exemplo `fotos/Lote 12/1.jpg`, `2.jpg`.

Nos dois modos, o resultado vai para `descricoes.xlsx`.

## Arquivos

| Arquivo | O que faz |
|---|---|
| `robo.js` | Lê os exemplos, prepara as fotos e pede a descrição ao Claude. Também roda sozinho pelo terminal. |
| `servidor.js` | Backend (Express) da página web. |
| `public/index.html` | Frontend. |
| `acesso/*.xlsx` | Descrições de exemplo do catálogo. |

O servidor não tem login. Use-o só no seu computador.
