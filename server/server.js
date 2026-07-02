/**
 * Sistema de Chat Basico - Arquitetura Publish/Subscribe
 * -------------------------------------------------------
 * Broker: Aedes (implementacao MQTT em Node.js)
 * Transporte para clientes web: MQTT sobre WebSocket
 * Servidor HTTP: Express (serve o cliente estatico)
 *
 * Componentes:
 *  - Broker MQTT (Aedes)           -> roteia mensagens por topico
 *  - Servidor MQTT/TCP (porta 1883) -> clientes MQTT nativos (ex.: scripts de teste, CLIs)
 *  - Servidor MQTT/WS  (porta 8888) -> clientes de navegador (mqtt.js)
 *  - Servidor HTTP     (porta 3000) -> serve a interface web (public/)
 */

const aedes = require('aedes')();
const { createServer } = require('aedes-server-factory');
const express = require('express');
const path = require('path');

const MQTT_TCP_PORT = 1883;
const MQTT_WS_PORT = 8888;
const HTTP_PORT = 3000;

// ---- Broker MQTT (TCP) ----
const tcpServer = createServer(aedes);
tcpServer.listen(MQTT_TCP_PORT, () => {
  console.log(`[broker] MQTT (TCP)  ouvindo na porta ${MQTT_TCP_PORT}`);
});

// ---- Broker MQTT sobre WebSocket (para navegador) ----
const wsServer = createServer(aedes, { ws: true });
wsServer.listen(MQTT_WS_PORT, () => {
  console.log(`[broker] MQTT (WS)   ouvindo na porta ${MQTT_WS_PORT}`);
});

// ---- Observabilidade do broker (eventos do padrao pub/sub) ----
aedes.on('client', (client) => {
  console.log(`[broker] cliente conectado:    ${client.id}`);
});

aedes.on('clientDisconnect', (client) => {
  console.log(`[broker] cliente desconectado: ${client.id}`);
});

aedes.on('subscribe', (subscriptions, client) => {
  if (!client) return;
  const topics = subscriptions.map((s) => s.topic).join(', ');
  console.log(`[broker] ${client.id} -> subscribe(${topics})`);
});

aedes.on('publish', (packet, client) => {
  // client === null quando a mensagem vem do proprio broker (ex.: mensagens de sistema)
  if (client && !packet.topic.startsWith('$SYS')) {
    console.log(`[broker] ${client.id} -> publish(${packet.topic}): ${packet.payload.toString()}`);
  }
});

// ---- Servidor HTTP (cliente web estatico) ----
const app = express();
app.use(express.static(path.join(__dirname, 'public')));
app.listen(HTTP_PORT, () => {
  console.log(`[http]   cliente web disponivel em http://localhost:${HTTP_PORT}`);
});

module.exports = { aedes };
