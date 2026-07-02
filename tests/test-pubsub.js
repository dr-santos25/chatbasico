/**
 * Testes e avaliacao da arquitetura Publish/Subscribe
 * ----------------------------------------------------
 * Executa contra o broker Aedes rodando em localhost:1883 (server.js precisa
 * estar em execucao).
 *
 * Testes cobertos (mapeando a etapa 4 do enunciado):
 *  1. Entrega correta   - mensagem publicada chega a todos os subscribers do topico
 *  2. Isolamento        - subscriber de outro topico NAO recebe a mensagem
 *  3. Multiplos usuarios simultaneos (escalabilidade) - N clientes, M mensagens cada
 *  4. Latencia          - tempo entre publish e recebimento (p50/p95/max)
 *  5. Reconexao         - cliente que reconecta volta a receber mensagens
 */

// Resolve o modulo "mqtt" a partir do node_modules da pasta server/,
// assim nao e necessario rodar "npm install" de novo dentro de tests/.
const path = require('path');
const mqtt = require(path.join(__dirname, '..', 'server', 'node_modules', 'mqtt'));

const BROKER_URL = 'mqtt://localhost:1883';
const results = [];

function log(name, ok, detail) {
  results.push({ name, ok, detail });
  console.log(`${ok ? 'PASS' : 'FAIL'} - ${name}${detail ? ' :: ' + detail : ''}`);
}

function connect(id) {
  return mqtt.connect(BROKER_URL, { clientId: id, clean: true, reconnectPeriod: 200 });
}

function wait(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

// ---------- Teste 1: entrega correta ----------
async function testEntregaCorreta() {
  return new Promise((resolve) => {
    const sub = connect('t1_sub');
    const pub = connect('t1_pub');
    sub.on('connect', () => sub.subscribe('chat/geral', () => {
      pub.publish('chat/geral', JSON.stringify({ sender: 'pub', content: 'ola' }));
    }));
    let done = false;
    const timer = setTimeout(() => {
      if (done) return;
      done = true;
      log('Entrega correta (1 pub -> 1 sub)', false, 'timeout');
      sub.end(true); pub.end(true);
      resolve();
    }, 3000);
    sub.on('message', (topic, payload) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      const data = JSON.parse(payload.toString());
      log('Entrega correta (1 pub -> 1 sub)', topic === 'chat/geral' && data.content === 'ola');
      sub.end(true); pub.end(true);
      resolve();
    });
  });
}

// ---------- Teste 2: isolamento entre topicos ----------
async function testIsolamentoTopicos() {
  return new Promise((resolve) => {
    const subGeral = connect('t2_sub_geral');
    const subDev = connect('t2_sub_dev');
    const pub = connect('t2_pub');
    let received = false;

    subDev.on('message', () => { received = true; });

    subGeral.on('connect', () => subGeral.subscribe('chat/geral'));
    subDev.on('connect', () => subDev.subscribe('chat/dev', () => {
      pub.publish('chat/geral', JSON.stringify({ sender: 'pub', content: 'so para #geral' }));
    }));

    setTimeout(() => {
      log('Isolamento entre topicos (sub de #dev nao recebe #geral)', received === false);
      subGeral.end(true); subDev.end(true); pub.end(true);
      resolve();
    }, 1000);
  });
}

// ---------- Teste 3: multiplos usuarios simultaneos ----------
async function testMultiplosUsuarios() {
  const N_SUBS = 20;
  const N_MSGS = 10;
  return new Promise((resolve) => {
    const subs = [];
    let totalExpected = N_SUBS * N_MSGS;
    let totalReceived = 0;
    let connected = 0;

    for (let i = 0; i < N_SUBS; i++) {
      const c = connect(`t3_sub_${i}`);
      c.on('connect', () => {
        c.subscribe('chat/carga', () => {
          connected++;
          if (connected === N_SUBS) startPublishing();
        });
      });
      c.on('message', () => { totalReceived++; });
      subs.push(c);
    }

    const pub = connect('t3_pub');
    function startPublishing() {
      let sent = 0;
      const interval = setInterval(() => {
        pub.publish('chat/carga', JSON.stringify({ sender: 'pub', content: `msg-${sent}` }));
        sent++;
        if (sent >= N_MSGS) clearInterval(interval);
      }, 15);
    }

    setTimeout(() => {
      log(
        `Multiplos usuarios simultaneos (${N_SUBS} subs x ${N_MSGS} msgs)`,
        totalReceived === totalExpected,
        `esperado=${totalExpected} recebido=${totalReceived}`
      );
      subs.forEach((c) => c.end(true));
      pub.end(true);
      resolve();
    }, 3000);
  });
}

// ---------- Teste 4: latencia de entrega ----------
async function testLatencia() {
  const N = 50;
  return new Promise((resolve) => {
    const sub = connect('t4_sub');
    const pub = connect('t4_pub');
    const latencies = [];
    let sent = 0;

    sub.on('connect', () => sub.subscribe('chat/latencia', () => {
      if (pub.connected) fireOne();
      else pub.on('connect', fireOne);
    }));

    function fireOne() {
      if (sent >= N) return finish();
      const t0 = Date.now();
      pub.publish('chat/latencia', JSON.stringify({ t0 }));
      sent++;
    }

    sub.on('message', (topic, payload) => {
      const { t0 } = JSON.parse(payload.toString());
      latencies.push(Date.now() - t0);
      setTimeout(fireOne, 5);
    });

    function finish() {
      latencies.sort((a, b) => a - b);
      const p50 = latencies[Math.floor(latencies.length * 0.5)];
      const p95 = latencies[Math.floor(latencies.length * 0.95)];
      const max = latencies[latencies.length - 1];
      log('Latencia de entrega (localhost)', true, `p50=${p50}ms p95=${p95}ms max=${max}ms (n=${latencies.length})`);
      sub.end(true); pub.end(true);
      resolve();
    }

    setTimeout(finish, 5000);
  });
}

// ---------- Teste 5: reconexao ----------
async function testReconexao() {
  return new Promise((resolve) => {
    const sub = connect('t5_sub');
    const pub = connect('t5_pub');
    let firstReceived = false;
    let secondReceived = false;

    sub.on('connect', () => {
      sub.subscribe('chat/reconexao', () => {
        pub.publish('chat/reconexao', JSON.stringify({ content: 'antes' }));
      });
    });

    sub.on('message', async (topic, payload) => {
      const data = JSON.parse(payload.toString());
      if (data.content === 'antes' && !firstReceived) {
        firstReceived = true;
        // Forca reconexao do subscriber
        sub.stream.destroy();
        await wait(600);
        pub.publish('chat/reconexao', JSON.stringify({ content: 'depois' }));
      } else if (data.content === 'depois') {
        secondReceived = true;
      }
    });

    setTimeout(() => {
      log('Reconexao (subscriber volta a receber apos queda)', firstReceived && secondReceived,
        `antes=${firstReceived} depois=${secondReceived}`);
      sub.end(true); pub.end(true);
      resolve();
    }, 3000);
  });
}

async function main() {
  console.log('=== Iniciando bateria de testes da arquitetura Pub/Sub ===\n');
  await testEntregaCorreta();
  await testIsolamentoTopicos();
  await testMultiplosUsuarios();
  await testLatencia();
  await testReconexao();

  const total = results.length;
  const passed = results.filter((r) => r.ok).length;
  console.log(`\n=== Resultado final: ${passed}/${total} testes aprovados ===`);
  process.exit(passed === total ? 0 : 1);
}

main();
