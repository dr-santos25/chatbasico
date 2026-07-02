const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  Table, TableRow, TableCell, WidthType, ShadingType,
  AlignmentType, PageBreak, BorderStyle,
} = require('docx');

function title(text) {
  return new Paragraph({ text, heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER, spacing: { after: 100 } });
}
function h1(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_1, spacing: { before: 320, after: 150 } });
}
function h2(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_2, spacing: { before: 220, after: 100 } });
}
function p(text) {
  return new Paragraph({ children: [new TextRun({ text })], spacing: { after: 140 } });
}
function note(text) {
  return new Paragraph({
    children: [new TextRun({ text: 'Dica: ' + text, italics: true, color: '178f6c' })],
    spacing: { after: 160 },
    shading: { type: ShadingType.CLEAR, fill: 'EAFBF4' },
  });
}
function warn(text) {
  return new Paragraph({
    children: [new TextRun({ text: 'Atencao: ' + text, italics: true, color: 'B8860B' })],
    spacing: { after: 160 },
    shading: { type: ShadingType.CLEAR, fill: 'FFF8E1' },
  });
}
function step(number, text) {
  return new Paragraph({
    children: [
      new TextRun({ text: `Passo ${number}. `, bold: true }),
      new TextRun({ text }),
    ],
    spacing: { after: 100 },
  });
}
function bullet(text) {
  return new Paragraph({ text, bullet: { level: 0 }, spacing: { after: 60 } });
}
function code(lines) {
  return new Paragraph({
    children: lines.flatMap((line, i) => {
      const run = new TextRun({ text: line || ' ', font: 'Consolas', size: 20 });
      return i < lines.length - 1 ? [run, new TextRun({ text: '', break: 1 })] : [run];
    }),
    shading: { type: ShadingType.CLEAR, fill: 'F2F2F2' },
    border: {
      top: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC' },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC' },
      left: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC' },
      right: { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC' },
    },
    spacing: { before: 80, after: 160 },
  });
}

function glossaryTable() {
  const rows = [
    ['Termo', 'O que significa'],
    ['Terminal / Prompt de Comando', 'Uma janela onde voce digita comandos de texto para o computador executar, em vez de clicar com o mouse.'],
    ['Node.js', 'Um programa que permite ao computador executar codigo JavaScript fora do navegador. E o "motor" que faz o servidor do chat funcionar.'],
    ['npm', 'Um programa que vem junto com o Node.js e serve para baixar "pecas prontas" (dependencias) que o projeto precisa para funcionar.'],
    ['Dependencia', 'Um pedaco de codigo pronto, feito por outra pessoa, que o projeto usa em vez de reinventar. Exemplo: a peca que sabe "falar" o protocolo MQTT.'],
    ['Servidor', 'O programa que fica "ligado" esperando pedidos, nesse caso, ele recebe as mensagens do chat e as entrega a quem esta escutando.'],
    ['Broker', 'A "central telefonica" do sistema: recebe uma mensagem publicada em uma sala e entrega a todos que estao naquela sala.'],
    ['Porta (port)', 'Um numero que identifica um "canal" de comunicacao no computador. Cada servico (chat, testes, etc.) usa uma porta diferente.'],
    ['localhost', 'Um endereco especial que significa "o meu proprio computador". Usado para acessar servidores que estao rodando na sua propria maquina.'],
    ['Repositorio / pasta do projeto', 'A pasta no seu computador onde ficam todos os arquivos do sistema de chat.'],
  ];
  const widths = [3200, 7500];
  return new Table({
    width: { size: 10700, type: WidthType.DXA },
    columnWidths: widths,
    rows: rows.map((cells, i) => new TableRow({
      children: cells.map((text, j) => new TableCell({
        width: { size: widths[j], type: WidthType.DXA },
        shading: i === 0 ? { type: ShadingType.CLEAR, fill: 'DCE6F5' } : undefined,
        children: [new Paragraph({ children: [new TextRun({ text, bold: i === 0, size: 20 })] })],
      })),
    })),
  });
}

function troubleshootTable() {
  const rows = [
    ['Mensagem de erro / problema', 'O que fazer'],
    [
      "'node' nao e reconhecido como um comando (Windows) ou 'command not found: node' (Mac)",
      'O Node.js nao foi instalado corretamente, ou o terminal foi aberto antes da instalacao terminar. Feche o terminal, abra novamente, e confira o Passo 2. Se persistir, reinstale o Node.js.',
    ],
    [
      'npm error ... EACCES ou "permission denied"',
      'Falta de permissao na pasta. No Mac/Linux, tente novamente colocando "sudo" na frente do comando (ex.: sudo npm install) e digite a senha do computador quando pedir.',
    ],
    [
      'Error: listen EADDRINUSE: address already in use :::3000 (ou :::1883 ou :::8888)',
      'Ja existe um servidor rodando nessa porta (provavelmente uma copia anterior deste mesmo servidor que voce esqueceu de fechar). Feche a janela do terminal onde ele esta rodando ou reinicie o computador, depois tente de novo.',
    ],
    [
      'A pagina do navegador nao abre / "nao e possivel acessar este site"',
      'Confirme que a janela do terminal com o servidor ainda esta aberta e mostrando as tres linhas de "ouvindo na porta...". Se ela foi fechada, o servidor parou. Volte ao Passo 6 e inicie de novo.',
    ],
    [
      'As mensagens no chat nao aparecem em outra aba/computador',
      'Confirme que ambas as abas estao na mesma sala (mesmo nome, ex.: #geral) e que o indicador de status mostra "online" (bolinha verde) na barra lateral.',
    ],
    [
      'Quero parar o servidor',
      'Clique na janela do terminal onde ele esta rodando e pressione as teclas Ctrl e C ao mesmo tempo (no Mac tambem e Ctrl+C, nao Cmd+C).',
    ],
  ];
  const widths = [4600, 6100];
  return new Table({
    width: { size: 10700, type: WidthType.DXA },
    columnWidths: widths,
    rows: rows.map((cells, i) => new TableRow({
      children: cells.map((text, j) => new TableCell({
        width: { size: widths[j], type: WidthType.DXA },
        shading: i === 0 ? { type: ShadingType.CLEAR, fill: 'DCE6F5' } : undefined,
        children: [new Paragraph({ children: [new TextRun({ text, bold: i === 0, size: 20 })] })],
      })),
    })),
  });
}

const doc = new Document({
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 } } },
    children: [
      title('Manual Passo a Passo'),
      new Paragraph({ text: 'Como executar o Sistema de Chat Pub/Sub no seu computador', heading: HeadingLevel.HEADING_2, alignment: AlignmentType.CENTER, spacing: { after: 60 } }),
      new Paragraph({
        children: [new TextRun({ text: 'Guia escrito para quem nunca usou terminal/linha de comando antes.', italics: true })],
        alignment: AlignmentType.CENTER, spacing: { after: 400 },
      }),

      h1('Antes de comecar'),
      p('Este manual vai te guiar, com todos os detalhes, para colocar o sistema de chat (o mesmo que foi entregue no arquivo .zip do projeto) funcionando no seu computador. Nao e necessario saber programar. Voce so vai precisar copiar e colar alguns comandos exatamente como estao escritos aqui.'),
      p('O processo tem 3 grandes etapas:'),
      bullet('1) Instalar um programa chamado Node.js (uma unica vez).'),
      bullet('2) Preparar a pasta do projeto (extrair o zip e instalar as pecas que faltam).'),
      bullet('3) Ligar o servidor e abrir o chat no navegador.'),
      note('Se voce nao souber o que e "terminal", "comando" ou "porta", ha um glossario explicando cada palavra no final deste manual.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('Parte 1 - Instalando o Node.js'),
      p('O Node.js e o programa que faz o "motor" do chat funcionar. Sem ele, os arquivos do projeto nao rodam sozinhos.'),
      step(1, 'Abra o navegador de internet (Chrome, Edge, Firefox, etc.) e acesse o site oficial: https://nodejs.org'),
      step(2, 'A pagina vai mostrar um botao verde grande de download. Escolha a versao chamada "LTS" (e a versao mais estavel e recomendada) - normalmente e o botao da esquerda ou o que estiver marcado como "Recommended for most users".'),
      step(3, 'Clique no botao para baixar. O arquivo vai para a pasta de "Downloads" do seu computador.'),
      step(4, 'Abra (de dois cliques) o arquivo baixado:'),
      bullet('No Windows, o arquivo termina em ".msi". Um assistente de instalacao vai abrir.'),
      bullet('No Mac, o arquivo termina em ".pkg". Um assistente de instalacao vai abrir.'),
      step(5, 'Siga o assistente clicando em "Next" (ou "Continuar") em todas as telas, aceitando os termos de uso, ate chegar no botao "Install" (ou "Instalar"). Depois clique em "Finish" (ou "Concluir").'),
      warn('Nao e necessario marcar nenhuma opcao extra durante a instalacao. As opcoes padrao (default) ja incluem tudo o que precisamos, inclusive o "npm", que sera usado mais adiante.'),
      step(6, 'Para confirmar que a instalacao deu certo, voce vai abrir o terminal. Veja como abrir dependendo do seu sistema:'),
      bullet('Windows: clique no menu Iniciar, digite "cmd" ou "Prompt de Comando" e pressione Enter.'),
      bullet('Mac: pressione as teclas Cmd + Espaco, digite "Terminal" e pressione Enter.'),
      step(7, 'Na janela preta (ou branca) que abriu, digite exatamente o comando abaixo e pressione Enter:'),
      code(['node -v']),
      p('Se aparecer algo como "v22.22.2" (um numero de versao comecando com "v"), a instalacao funcionou. Se aparecer uma mensagem de erro, veja a secao "Solucao de problemas" no final deste manual.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('Parte 2 - Preparando a pasta do projeto'),
      step(1, 'Localize o arquivo "chat-pubsub-codigo-fonte.zip" que voce recebeu (provavelmente esta na pasta "Downloads").'),
      step(2, 'Extraia (descompacte) o arquivo zip:'),
      bullet('Windows: clique com o botao direito do mouse sobre o arquivo e escolha "Extrair tudo..." e depois "Extrair".'),
      bullet('Mac: de dois cliques sobre o arquivo zip; ele sera descompactado automaticamente na mesma pasta.'),
      step(3, 'Depois de extrair, voce vai ter uma pasta chamada "chat-pubsub" contendo, entre outras, as subpastas "server", "tests" e "diagrams". Mova essa pasta para um lugar facil de encontrar, por exemplo a Area de Trabalho (Desktop).'),
      note('Anote o caminho completo da pasta. Por exemplo, se voce a moveu para a Area de Trabalho, o caminho no Windows sera algo como C:\\Users\\SeuNome\\Desktop\\chat-pubsub e no Mac sera algo como /Users/SeuNome/Desktop/chat-pubsub.'),
      step(4, 'Abra o terminal novamente (veja o Passo 6 da Parte 1 se precisar relembrar como abrir).'),
      step(5, 'Voce precisa "entrar" na pasta do servidor usando o comando cd (que significa "change directory", ou seja, "mudar de pasta"). Digite o comando abaixo, mas troque o caminho pelo caminho real da sua pasta, e pressione Enter:'),
      code([
        '# Exemplo no Windows:',
        'cd C:\\Users\\SeuNome\\Desktop\\chat-pubsub\\server',
        '',
        '# Exemplo no Mac:',
        'cd /Users/SeuNome/Desktop/chat-pubsub/server',
      ]),
      note('Um jeito mais facil de acertar o caminho: digite "cd " (com um espaco depois), depois arraste a pasta "server" do seu explorador de arquivos direto para dentro da janela do terminal. O caminho completo sera preenchido automaticamente. Ai e so pressionar Enter.'),
      step(6, 'Agora voce vai instalar as "pecas" (dependencias) que o projeto precisa para funcionar. Digite o comando abaixo e pressione Enter:'),
      code(['npm install']),
      p('Isso pode demorar de alguns segundos a poucos minutos, dependendo da velocidade da sua internet. Vao aparecer varias linhas de texto na tela - isso e normal, e o npm baixando as pecas necessarias. Quando terminar, a linha de comando volta a aparecer livre para digitar (geralmente com uma mensagem do tipo "added 150 packages").'),
      warn('Voce so precisa fazer o "npm install" uma unica vez por computador (a menos que apague a pasta e extraia o zip de novo).'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('Parte 3 - Ligando o servidor e usando o chat'),
      step(1, 'Ainda na mesma janela de terminal (dentro da pasta "server"), digite o comando abaixo e pressione Enter:'),
      code(['node server.js']),
      step(2, 'Se tudo deu certo, vao aparecer estas tres linhas na tela:'),
      code([
        '[broker] MQTT (TCP)  ouvindo na porta 1883',
        '[broker] MQTT (WS)   ouvindo na porta 8888',
        '[http]   cliente web disponivel em http://localhost:3000',
      ]),
      warn('NAO feche essa janela do terminal, e NAO pressione Enter de novo nela. Ela precisa ficar aberta o tempo todo enquanto voce estiver usando o chat - e o servidor "ligado". Se voce fechar essa janela, o chat para de funcionar.'),
      step(3, 'Abra o navegador de internet e digite o seguinte endereco na barra de enderecos (nao e uma busca no Google, e um endereco direto):'),
      code(['http://localhost:3000']),
      step(4, 'Vai aparecer a tela de login do chat. Digite um nome (por exemplo, "Diogo") e clique em "Conectar".'),
      step(5, 'Voce entra automaticamente na sala "#geral". Digite uma mensagem na caixa de texto na parte de baixo e clique em "Enviar" (ou pressione Enter).'),
      step(6, 'Para testar de verdade o "publish/subscribe" (ou seja, ver uma mensagem sendo entregue de um usuario para outro), abra uma segunda aba do navegador, acesse http://localhost:3000 novamente, entre com outro nome (por exemplo, "Mariana"), e mande mensagens de um lado para o outro. As mensagens devem aparecer nas duas abas, na mesma sala, quase instantaneamente.'),
      step(7, 'Voce tambem pode clicar nos nomes de sala na barra lateral esquerda (#geral, #dev, #aleatorio) para trocar de sala. Mensagens de uma sala nao aparecem em outra - cada sala e um "topico" isolado.'),
      step(8, 'Quando terminar de usar o chat, volte na janela do terminal e pressione as teclas Ctrl e C ao mesmo tempo para desligar o servidor.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('Parte 4 - Rodando os testes automatizados (opcional)'),
      p('O projeto tambem inclui uma bateria de testes automatizados que verifica se o sistema esta entregando as mensagens corretamente. Isso e opcional e mais voltado a quem quer conferir o funcionamento tecnico do sistema.'),
      step(1, 'Deixe o servidor rodando (Parte 3, Passo 1) em uma janela de terminal.'),
      step(2, 'Abra uma segunda janela de terminal (sem fechar a primeira).'),
      step(3, 'Na nova janela, entre na pasta "tests" do projeto, do mesmo jeito que fez na Parte 2, Passo 5, mas apontando para a pasta "tests" em vez de "server". Exemplo:'),
      code(['cd C:\\Users\\SeuNome\\Desktop\\chat-pubsub\\tests']),
      step(4, 'Digite o comando abaixo e pressione Enter:'),
      code(['node test-pubsub.js']),
      p('Voce vai ver uma lista com o resultado de cada teste, terminando com algo como "Resultado final: 5/5 testes aprovados". Isso confirma que o sistema esta funcionando como esperado.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('Solucao de problemas comuns'),
      troubleshootTable(),

      new Paragraph({ children: [new PageBreak()] }),
      h1('Glossario'),
      glossaryTable(),

      new Paragraph({ text: '', spacing: { before: 300 } }),
      h1('Resumo rapido (para quem ja fez tudo uma vez)'),
      code([
        'cd caminho/da/pasta/chat-pubsub/server',
        'npm install        (apenas na primeira vez)',
        'node server.js     (deixa essa janela aberta)',
        '',
        'Depois, no navegador: http://localhost:3000',
      ]),
    ],
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(path.join(__dirname, 'Manual_Passo_a_Passo_Chat_PubSub.docx'), buf);
  console.log('Manual gerado com sucesso.');
});
