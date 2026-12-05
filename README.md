# Minhas Finanças (Android)

App de celular que lê e grava a planilha **Controle 2026.xlsx** direto no OneDrive pessoal.

- **Resumo:** sobra prevista no mês, quanto das receitas já está comprometido, ritmo de compras comparado com o mês passado, alertas (categoria acima da média, parcelas novas, saldo negativo na projeção, meta fora do ritmo), gastos por cartão e por categoria, últimos 6 meses e lista de lançamentos. Para trocar de mês, deslize o dedo para os lados.
- **Projeção:** saldo mês a mês pelo número de meses que você escolher, com a mesma lógica da aba Projeção da planilha (receitas, cartões já lançados, gasto avulso estimado, contas fixas e reserva). Tem também o simulador "E se eu comprar…?".
- **Metas:** você escreve a meta, o valor, quanto já tem e o prazo (opcional). O app calcula quanto guardar por mês, se cabe na sua sobra e onde cortar para chegar lá. As metas ficam no celular e na aba **Metas** da planilha (tabela `tblMetas`).
- **Lançar (botão +):** valor, descrição com sugestões dos lançamentos anteriores, conta, categoria, tipo (à vista, parcelado ou fixo) e mês da fatura. O mês da fatura é preenchido sozinho pela regra da planilha.
- Cada lançamento entra no fim da tabela `tblLanc`, com as mesmas fórmulas da planilha. Sem internet, ou com a planilha bloqueada no Excel, ele fica numa fila e é enviado depois. O app nunca sobrescreve uma versão mais nova da planilha.

## Como instalar

1. Abra a página **Releases** deste repositório no celular (logado no GitHub) e baixe `MinhasFinancas.apk`, em "ultima-versao".
2. Toque no arquivo e permita "instalar apps de fontes desconhecidas" para o navegador, se o Android pedir.
3. Abra o app e entre com a conta Microsoft do OneDrive.

Para atualizar, baixe o novo `.apk` e instale por cima. Os dados e o login continuam.

## Como o .apk é gerado

A cada envio para `main`, o GitHub Actions (`.github/workflows/gerar-apk.yml`):

1. cria o projeto Android com o Capacitor;
2. ajusta o retorno do login, os ícones e a versão (`scripts/ajustar-android.js`);
3. compila e assina com a chave guardada nos *secrets* do repositório;
4. publica o resultado na Release `ultima-versao`.

Antes do primeiro build, crie em **Settings → Secrets and variables → Actions** os dois secrets abaixo:

- `ANDROID_KEYSTORE_B64`: conteúdo do arquivo `ANDROID_KEYSTORE_B64.txt`;
- `ANDROID_KEYSTORE_SENHA`: a senha da chave.

Guarde também o arquivo `minhas-financas.keystore` num lugar seguro. Sem ele, as próximas versões não instalam por cima da atual: seria preciso desinstalar o app e instalar de novo.

## Estrutura

| Arquivo | O que faz |
|---|---|
| `www/index.html`, `www/css/app.css` | Telas |
| `www/js/app.js` | Interação e desenho das telas |
| `www/js/dados.js` | Cache, fila de lançamentos, sincronização e cálculos do resumo |
| `www/js/planilha.js` | Leitura das tabelas `tblLanc`/`tblMensal` e escrita de novas linhas no XML do .xlsx |
| `www/js/conta-microsoft.js` | Login Microsoft (OAuth + PKCE) e upload/download no OneDrive |

## Configuração no Azure

- Registro: **Minhas Finanças**. O ID do cliente fica em `www/js/conta-microsoft.js`.
- Contas: organizacionais **e pessoais** da Microsoft.
- Redirecionamento (cliente público/nativo): `com.paulo.minhasfinancas://auth`.
- "Permitir fluxos de clientes públicos": **Sim**.
- Permissões delegadas do Microsoft Graph: `Files.ReadWrite`, `offline_access` e `User.Read`.

## Observações

- Os totais da planilha (abas Resumo e Base BI) só se atualizam quando ela é aberta no Excel. O app calcula o resumo sozinho a partir dos lançamentos.
- Contas fixas e saldo em conta vêm da tabela `tblMensal`.
