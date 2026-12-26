# Controle de Estoque · Exemplo

Demonstração de um sistema simples de controle de estoque para desktop, em um único arquivo HTML. Todos os produtos, saldos e movimentações são fictícios. Funciona offline, sem instalação, sem servidor e sem dependências externas.

![Prévia do Controle de Estoque](docs/preview.png)

## Por que este projeto existe

Na empresa onde trabalho, cuidamos do estoque de um dos clientes usando uma planilha pouco intuitiva, que tornava a conferência lenta e confusa. Ninguém me pediu uma solução — mas, vendo o problema de perto todos os dias, decidi agir por conta própria: criei este controle de estoque em um único arquivo HTML, simples de abrir no celular ou no PC e fácil de passar para o cliente verificar no computador dele, sem instalar nada. Foi uma iniciativa minha para melhorar um processo real do trabalho, e esta é a versão pública dessa ideia, com produtos e movimentações fictícios.

## Recursos

- **Saldo em estoque** calculado a partir das movimentações, com indicação de estoque baixo, zerado ou negativo.
- **Lançamento em lote** de entradas e saídas, com soma automática de itens iguais e remoção antes de confirmar.
- **Confirmação com impacto no saldo** e aviso quando uma saída deixa o saldo negativo.
- **Histórico** pesquisável por material e filtrável por operação, ignorando acentos na busca.
- **Exportação em CSV** com separador `;` e BOM UTF-8, compatível com Excel, LibreOffice e Google Sheets.
- **Salvamento automático** no armazenamento local do navegador e botão para restaurar os dados de exemplo.

## Como usar

1. Baixe o projeto ou clone o repositório.
2. Abra `index.html` em um navegador de desktop (Chrome, Edge ou Firefox).
3. Pronto: não precisa instalar nada nem rodar build.

Alternativa via terminal, dentro da pasta do projeto:

```bash
python3 -m http.server 8000
```

Depois abra `http://localhost:8000` no navegador.

> O layout foi feito para telas de desktop (largura a partir de cerca de 1024 px). Não há versão mobile.

## Dados de exemplo

- São 8 produtos fictícios, 20 movimentações iniciais e saldos calculados a partir delas.
- Os dados ficam salvos somente no `localStorage` do navegador usado.
- Para voltar ao estado inicial, clique em **Restaurar exemplo**. Limpar os dados do site no navegador também funciona: o exemplo é recriado na próxima abertura.
- Se a página for aberta novamente, as movimentações registradas são preservadas.

## Personalizar

Tudo fica em `index.html`:

| O que mudar | Onde procurar |
| --- | --- |
| Catálogo de produtos, mínimos e IDs | constante `PRODUTOS` |
| Movimentações iniciais de exemplo | constante `MOVIMENTOS_EXEMPLO` |
| Chave usada no armazenamento local | constante `CHAVE_ESTADO` |
| Cores e espaçamentos | variáveis no início do bloco `<style>` |

As datas do exemplo são geradas em relação ao momento em que o exemplo é criado ou restaurado, por isso o histórico sempre parece recente.

## Privacidade e segurança

- Nenhuma requisição externa: sem CDN, fontes, imagens remotas, analytics ou backend.
- Nenhum dado sai do navegador; o arquivo pode ser usado offline.
- Os dados ficam restritos àquele navegador e àquela máquina. Em outro navegador, o exemplo começa do zero.
- Para usar com dados reais, seria necessário adicionar controle de acesso, backup e uma estratégia própria de armazenamento.

## Backend opcional com Google Apps Script

A demonstração não precisa de servidor e não chama nenhuma URL. Só use esta parte se quiser guardar as movimentações em uma planilha do Google Sheets. O código abaixo é uma cópia de [`docs/apps-script-exemplo.gs`](docs/apps-script-exemplo.gs).

### Como publicar como App da Web

1. Crie uma planilha no Google Sheets e uma aba chamada `Movimentacoes`.
2. Na planilha, abra **Extensões > Apps Script**.
3. Apague o conteúdo do editor, cole o código abaixo e salve.
4. Clique em **Implantar > Nova implantação** e escolha **App da Web**.
5. Em **Executar como**, selecione sua conta. Em **Quem pode acessar**, escolha **Qualquer pessoa** para que o HTML consiga chamar a URL sem login.
6. Autorize as permissões e copie a URL gerada.

> **Atenção:** com acesso liberado para "Qualquer pessoa", quem tiver a URL consegue ler e gravar na planilha. Use apenas com dados fictícios em demonstrações públicas. Para dados reais, restrinja o acesso, adicione autenticação e valide as entradas no servidor.

### Código do Apps Script

```javascript
// Exemplo opcional de backend com Google Apps Script para uma planilha.
// Não é usado pela demo offline. Crie uma aba chamada "Movimentacoes".
// Publicação: Implantar > Nova implantação > App da Web.

const ABA = 'Movimentacoes';

function doGet(e) {
  return responder(e);
}

function doPost(e) {
  return responder(e);
}

function responder(e) {
  const p = (e && e.parameter) || {};
  const acao = p.acao || 'listar';

  try {
    if (acao === 'listar') {
      return json({ ok: true, movimentacoes: listar() });
    }

    if (acao === 'adicionar') {
      const produto = String(p.produto || '').trim();
      const tipo = String(p.tipo || '');
      const quantidade = Number(p.quantidade);

      if (!produto || (tipo !== 'entrada' && tipo !== 'saida') || !Number.isInteger(quantidade) || quantidade <= 0) {
        return json({ ok: false, erro: 'Dados inválidos.' });
      }

      adicionar(produto, tipo, quantidade);
      return json({ ok: true });
    }

    return json({ ok: false, erro: 'Ação desconhecida.' });
  } catch (erro) {
    return json({ ok: false, erro: String(erro) });
  }
}

function planilha() {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA);
  if (!aba) {
    throw new Error('A aba "' + ABA + '" não existe.');
  }
  return aba;
}

function garantirCabecalho(aba) {
  if (aba.getLastRow() === 0) {
    aba.appendRow(['Data', 'Produto', 'Tipo', 'Quantidade']);
  }
}

function listar() {
  const aba = planilha();
  if (aba.getLastRow() < 2) return [];

  const dados = aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues();
  const lista = [];

  for (let i = 0; i < dados.length; i++) {
    const linha = dados[i];
    if (!linha[1]) continue;

    lista.push({
      data: linha[0] instanceof Date ? linha[0].toISOString() : String(linha[0]),
      produto: String(linha[1]),
      tipo: String(linha[2]),
      quantidade: Number(linha[3])
    });
  }

  return lista;
}

function adicionar(produto, tipo, quantidade) {
  const trava = LockService.getScriptLock();
  trava.waitLock(5000);

  try {
    const aba = planilha();
    garantirCabecalho(aba);
    aba.appendRow([new Date(), produto, tipo, quantidade]);
  } finally {
    trava.releaseLock();
  }
}

function json(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}
```

### Como chamar do HTML

```javascript
const URL_APPS_SCRIPT = 'COLE_AQUI_A_URL_DO_APP_DA_WEB';

async function listarMovimentacoes() {
  const resposta = await fetch(URL_APPS_SCRIPT + '?acao=listar');
  return resposta.json();
}

async function adicionarMovimentacao(produto, tipo, quantidade) {
  const parametros = new URLSearchParams({ acao: 'adicionar', produto, tipo, quantidade });
  const resposta = await fetch(URL_APPS_SCRIPT + '?' + parametros);
  return resposta.json();
}
```

A planilha ganha o cabeçalho `Data`, `Produto`, `Tipo` e `Quantidade` na primeira gravação. Este repositório não traz nenhuma URL publicada: a versão principal continua local e sem requisições externas.

## Estrutura do projeto

```text
controle-de-estoque/
├── index.html          # aplicação completa (HTML, CSS e JavaScript)
├── README.md           # esta documentação
├── LICENSE             # licença MIT
└── docs/
    ├── preview.png     # captura da tela inicial com dados de exemplo
    └── apps-script-exemplo.gs  # backend opcional em Google Apps Script (não usado pela demo)
```

O arquivo `docs/apps-script-exemplo.gs` é só uma referência para quem quiser ligar o sistema a uma planilha do Google no futuro. A demo continua funcionando sozinha, sem ele.

## Limitações

- Uso individual e local: não há login, multiusuário nem sincronização entre dispositivos.
- O catálogo é fixo no código; não há tela para cadastrar ou excluir produtos.
- A exportação é em CSV, não em `.xlsx`.
- É uma demonstração didática, não um sistema fiscal ou de gestão empresarial.

## Licença

MIT © 2026 Douglas Soares Paz. Veja o arquivo [LICENSE](LICENSE).
