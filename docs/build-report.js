const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  AlignmentType, PageBreak, ExternalHyperlink,
} = require('docx');

const DIAGRAMS = path.join(__dirname, '..', 'diagrams');

function h1(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_1, spacing: { before: 300, after: 150 } });
}
function h2(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_2, spacing: { before: 200, after: 100 } });
}
function p(text, opts = {}) {
  return new Paragraph({ children: [new TextRun({ text, ...opts })], spacing: { after: 120 } });
}
function bullet(text) {
  return new Paragraph({ text, bullet: { level: 0 }, spacing: { after: 60 } });
}
function code(lines) {
  return lines.map((line) => new Paragraph({
    children: [new TextRun({ text: line || ' ', font: 'Consolas', size: 18 })],
    spacing: { after: 0 },
    shading: { type: ShadingType.CLEAR, fill: 'F2F2F2' },
  }));
}
function image(file, width, height) {
  return new Paragraph({
    children: [new ImageRun({ type: 'png', data: fs.readFileSync(path.join(DIAGRAMS, file)), transformation: { width, height } })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 100, after: 100 },
  });
}
function caption(text) {
  return new Paragraph({
    children: [new TextRun({ text, italics: true, size: 18, color: '555555' })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 200 },
  });
}

function resultTable() {
  const rows = [
    ['Teste', 'Objetivo', 'Resultado'],
    ['Entrega correta', '1 publisher, 1 subscriber no mesmo topico', 'PASS'],
    ['Isolamento entre topicos', 'Subscriber de #dev nao recebe mensagens de #geral', 'PASS'],
    ['Multiplos usuarios simultaneos', '20 subscribers x 10 mensagens (200 entregas esperadas)', 'PASS - 200/200 entregues'],
    ['Latencia de entrega', 'Tempo entre publish e recebimento (50 amostras, localhost)', 'PASS - p50=0ms, p95=1ms, max=41ms'],
    ['Reconexao', 'Subscriber derruba conexao e volta a receber mensagens', 'PASS'],
  ];
  const widths = [2600, 5200, 2900];
  return new Table({
    width: { size: 10700, type: WidthType.DXA },
    columnWidths: widths,
    rows: rows.map((cells, i) => new TableRow({
      children: cells.map((text, j) => new TableCell({
        width: { size: widths[j], type: WidthType.DXA },
        shading: i === 0 ? { type: ShadingType.CLEAR, fill: 'DCE6F5' } : undefined,
        children: [new Paragraph({
          children: [new TextRun({ text, bold: i === 0, size: 20 })],
        })],
      })),
    })),
  });
}

const doc = new Document({
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 } } }, // A4
    children: [
      new Paragraph({ text: 'Trabalho Pratico - Arquitetura Publish/Subscribe', heading: HeadingLevel.TITLE, alignment: AlignmentType.CENTER, spacing: { after: 100 } }),
      new Paragraph({ text: 'Sistema de Chat Basico', heading: HeadingLevel.HEADING_2, alignment: AlignmentType.CENTER, spacing: { after: 60 } }),
      new Paragraph({
        children: [new TextRun({ text: 'Sistemas de Informacao - Engenharia de Software II', italics: true })],
        alignment: AlignmentType.CENTER,
      }),
      new Paragraph({
        children: [new TextRun({ text: 'Professor: Carlos Severiano', italics: true })],
        alignment: AlignmentType.CENTER, spacing: { after: 400 },
      }),

      h1('1. Pesquisa e revisao de trabalhos relacionados'),
      p('A arquitetura publish/subscribe (pub/sub) e um padrao de comunicacao assincrona amplamente adotado em sistemas distribuidos, no qual produtores de mensagens (publishers) nao enviam dados diretamente aos consumidores (subscribers). Em vez disso, um intermediario - o broker - recebe as mensagens publicadas em um topico e as encaminha a todos os clientes inscritos naquele topico. Esse desacoplamento espacial (publisher e subscriber nao precisam se conhecer), temporal (nao precisam estar ativos ao mesmo tempo, dependendo do broker) e de sincronizacao torna o padrao especialmente adequado para sistemas de chat, filas de eventos e notificacoes em tempo real.'),
      h2('1.1 Modelos de entrega de mensagens'),
      bullet('Topic-based: subscribers se inscrevem em topicos nomeados (ex.: chat/geral); e o modelo adotado neste trabalho.'),
      bullet('Content-based: a entrega depende do conteudo da mensagem, avaliado contra filtros definidos pelo subscriber.'),
      bullet('Type-based: comum em ecossistemas orientados a objetos, onde a inscricao ocorre pelo tipo/classe do evento.'),
      h2('1.2 Protocolos e tecnologias avaliadas'),
      bullet('MQTT: protocolo leve, orientado a topicos, criado para redes com restricao de banda (IoT); suporta niveis de QoS (0, 1 e 2).'),
      bullet('AMQP (RabbitMQ): protocolo mais robusto, com exchanges, filas e roteamento flexivel; maior overhead operacional.'),
      bullet('Redis Pub/Sub: simples e rapido, porem sem persistencia de mensagens nao entregues (fire-and-forget).'),
      p('Para este trabalho foi escolhido o MQTT, implementado atraves do broker Aedes (Node.js), por permitir tanto conexoes MQTT nativas (TCP, porta 1883) quanto conexoes de navegadores web via MQTT-sobre-WebSocket (porta 8888), sem exigir infraestrutura externa.'),
      h2('1.3 Desafios identificados na literatura'),
      bullet('Garantir ordenacao e entrega consistente das mensagens em cenarios de alta concorrencia.'),
      bullet('Escalabilidade do broker quando o numero de subscribers por topico cresce (fan-out).'),
      bullet('Tratamento de desconexoes e reconexoes sem perda de mensagens (sessoes persistentes, QoS > 0).'),
      bullet('Seguranca: autenticacao de clientes e controle de acesso por topico (ACL), fora do escopo deste MVP academico.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('2. Projeto da arquitetura'),
      p('A arquitetura proposta segue o padrao pub/sub classico com tres papeis: publishers (usuarios enviando mensagens), broker (Aedes, responsavel pelo roteamento) e subscribers (usuarios inscritos em uma sala/topico). Cada sala de chat corresponde a um topico MQTT (ex.: chat/geral, chat/dev, chat/aleatorio).'),
      h2('2.1 Diagrama de componentes'),
      image('componentes.png', 560, 300),
      caption('Figura 1 - Componentes da arquitetura: clientes web conectam-se ao broker Aedes via WebSocket; clientes MQTT nativos (scripts de teste) conectam-se via TCP.'),
      h2('2.2 Diagrama de sequencia'),
      image('sequencia.png', 480, 420),
      caption('Figura 2 - Fluxo de publish/subscribe: apenas os clientes inscritos no topico chat/geral recebem a mensagem publicada por A.'),
      h2('2.3 Formato das mensagens'),
      ...code([
        '{',
        '  "sender": "diogo",',
        '  "content": "ola pessoal",',
        '  "timestamp": 1751462400000',
        '}',
      ]),
      p('O topico segue o padrao chat/<sala>, permitindo filtragem nativa pelo broker sem necessidade de logica adicional no servidor de aplicacao.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('3. Implementacao do sistema'),
      p('O sistema foi implementado em Node.js, dividido em tres partes: o broker/servidor, o cliente web e a suite de testes automatizados.'),
      h2('3.1 Tecnologias utilizadas'),
      bullet('aedes - implementacao de broker MQTT em Node.js (embutido no processo do servidor).'),
      bullet('aedes-server-factory - expõe o broker tanto via TCP quanto via WebSocket.'),
      bullet('express - serve os arquivos estaticos do cliente web (HTML/CSS/JS).'),
      bullet('mqtt.js - biblioteca cliente MQTT, usada tanto no navegador quanto nos scripts de teste em Node.js.'),
      h2('3.2 Servidor (server.js)'),
      p('O servidor inicializa o broker Aedes e expoe dois listeners: um MQTT/TCP (porta 1883) para clientes nativos, e um MQTT/WebSocket (porta 8888) para o cliente web. Um servidor HTTP Express (porta 3000) serve a interface do chat.'),
      ...code([
        'const aedes = require("aedes")();',
        'const { createServer } = require("aedes-server-factory");',
        '',
        'createServer(aedes).listen(1883);              // MQTT/TCP',
        'createServer(aedes, { ws: true }).listen(8888); // MQTT/WebSocket',
        '',
        'aedes.on("publish", (packet, client) => {',
        '  if (client) console.log(`${client.id} -> ${packet.topic}`);',
        '});',
      ]),
      h2('3.3 Cliente web'),
      p('O cliente e uma pagina HTML/JS que usa mqtt.js para conectar-se ao broker via WebSocket. Ao trocar de sala, o cliente executa unsubscribe do topico anterior e subscribe no novo; ao enviar uma mensagem, executa publish no topico da sala atual.'),
      ...code([
        'client = mqtt.connect("ws://localhost:8888");',
        'client.subscribe("chat/geral");',
        'client.publish("chat/geral", JSON.stringify({ sender, content, timestamp }));',
        'client.on("message", (topic, payload) => renderMessage(JSON.parse(payload)));',
      ]),
      p('A interface (index.html) oferece selecao de sala pela barra lateral, indicador de status de conexao e distincao visual entre mensagens proprias e de terceiros.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('4. Testes e avaliacao'),
      p('Foi desenvolvida uma suite de testes automatizados (tests/test-pubsub.js) usando clientes MQTT reais conectados ao broker em execucao, cobrindo corretude funcional, isolamento entre topicos, comportamento sob carga com multiplos usuarios simultaneos, latencia de entrega e recuperacao apos reconexao.'),
      resultTable(),
      new Paragraph({ text: '', spacing: { after: 200 } }),
      h2('4.1 Discussao dos resultados'),
      bullet('Corretude: mensagens publicadas em um topico sao entregues a todos e apenas aos clientes inscritos naquele topico especifico, confirmando o isolamento esperado do modelo topic-based.'),
      bullet('Escalabilidade: com 20 subscribers simultaneos recebendo 10 mensagens cada (200 entregas), nao houve perda de mensagens, indicando que o broker Aedes suporta bem o fan-out em escala moderada, compativel com uma sala de chat tipica.'),
      bullet('Latencia: em ambiente local (localhost), a latencia mediana foi de 0-1ms, com pico maximo de 41ms atribuivel a garbage collection/agendamento do event loop do Node.js, valores compativeis com uso em chat em tempo real.'),
      bullet('Resiliencia: o subscriber que teve a conexao TCP forcadamente encerrada foi capaz de reconectar automaticamente (reconnectPeriod) e voltar a receber mensagens publicadas apos a reconexao, sem intervencao manual.'),
      p('Limitacoes observadas: os testes foram executados em ambiente local (sem latencia de rede real) e com QoS 0 (sem garantia de entrega). Para um ambiente de producao, recomenda-se avaliar QoS 1/2, autenticacao de clientes e testes de carga com um numero maior de usuarios e topicos.'),

      new Paragraph({ children: [new PageBreak()] }),
      h1('5. Consideracoes finais'),
      p('O trabalho demonstrou, na pratica, os principais conceitos da arquitetura publish/subscribe aplicados a um sistema de chat basico: desacoplamento entre remetentes e destinatarios, roteamento por topico, e comunicacao assincrona em tempo real via broker MQTT. A escolha do Aedes permitiu implementar um broker funcional sem dependencias externas, enquanto o suporte nativo a WebSocket viabilizou o uso direto a partir de um navegador, sem gateways adicionais.'),
      p('Como trabalhos futuros, sugere-se: persistencia de historico de mensagens (Redis/Postgres), autenticacao e controle de acesso por sala, suporte a mensagens privadas (topicos por usuario), e testes de carga em ambiente distribuido (multiplas maquinas) para avaliar a arquitetura sob latencia de rede real.'),
      h2('Repositorio e codigo-fonte'),
      p('O codigo completo (servidor, cliente web e suite de testes) esta organizado nas pastas server/, tests/ e diagrams/, podendo ser versionado em um repositorio Git (GitHub/GitLab) conforme recomendado no enunciado do trabalho.'),
    ],
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(path.join(__dirname, 'Trabalho_Pratico_Chat_PubSub.docx'), buf);
  console.log('Relatorio gerado com sucesso.');
});
