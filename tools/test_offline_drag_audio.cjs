const { chromium } = require('C:/Users/henrique.chaves/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/playwright');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname, '..');
const out = path.join(root, 'teste_offline_arrastar_audios');
const url = process.env.AGRES_OFFLINE_TEST_URL || 'http://127.0.0.1:8780/';
fs.mkdirSync(out, { recursive: true });
const samples = 800;
const wav = Buffer.alloc(44 + samples * 2);
wav.write('RIFF', 0); wav.writeUInt32LE(wav.length - 8, 4); wav.write('WAVEfmt ', 8); wav.writeUInt32LE(16, 16); wav.writeUInt16LE(1, 20); wav.writeUInt16LE(1, 22); wav.writeUInt32LE(8000, 24); wav.writeUInt32LE(16000, 28); wav.writeUInt16LE(2, 32); wav.writeUInt16LE(16, 34); wav.write('data', 36); wav.writeUInt32LE(samples * 2, 40);
const originalHash = crypto.createHash('sha256').update(wav).digest('hex');
const image = fs.readFileSync(path.join(root, 'assets', 'logo_agres.png'));
const results = [], errors = [];

(async () => {
  const browser = await chromium.launch({ executablePath: 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', headless: true });
  const context = await browser.newContext({ viewport: { width: 1440, height: 1000 }, serviceWorkers: 'block' });
  const page = await context.newPage(); page.setDefaultTimeout(20000);
  page.on('pageerror', (error) => errors.push(error.message));
  const ready = () => page.waitForFunction(() => typeof db !== 'undefined' && document.querySelectorAll('[data-audio-drop]').length === 1 && document.querySelectorAll('[data-photo-drop]').length === 8);
  const settled = () => page.waitForFunction(() => mediaImportsPending === 0);
  const state = () => page.evaluate(() => structuredClone(draft));
  const run = async (name, fn) => {
    try { await fn(); results.push({ name, passed: true }); console.log('OK ' + name); }
    catch (error) { results.push({ name, passed: false, error: error.stack }); await page.screenshot({ path: path.join(out, 'falha.png') }); throw error; }
  };
  const choose = async (names) => {
    await page.locator('#audioFiles').setInputFiles(names.map((name) => ({ name, mimeType: 'audio/wav', buffer: wav }))); await settled();
  };
  const drop = async (names, { wait = true, target = '[data-audio-drop]', type = 'audio/wav', bytes = [...wav] } = {}) => {
    await page.evaluate(({ names, target, type, bytes }) => {
      const transfer = new DataTransfer(); names.forEach((name) => transfer.items.add(new File([new Uint8Array(bytes)], name, { type })));
      document.querySelector(target).dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, bubbles: true, cancelable: true }));
    }, { names, target, type, bytes });
    if (wait) await settled();
  };
  const names = async () => (await state()).audios.map((item) => item.name);
  try {
    await page.goto(url, { waitUntil: 'networkidle' }); await ready();
    await run('Mesmo botao seleciona varios audios e possui area para arrastar', async () => {
      assert.notEqual(await page.locator('#audioFiles').getAttribute('multiple'), null);
      assert.equal(await page.locator('[data-audio-drop] .audio-drop-hint').innerText(), 'Solte os áudios aqui');
      assert.equal(await page.locator('[data-audio-drop] #audiosList').count(), 1);
      assert.equal(await page.locator('[data-intranet-route]').count(), 0);
    });
    await run('Selecionar tres audios adiciona todos na ordem escolhida', async () => {
      await choose(['primeiro.wav', 'segundo.wav', 'terceiro.wav']);
      assert.deepEqual(await names(), ['primeiro.wav', 'segundo.wav', 'terceiro.wav']); assert.equal(await page.locator('#audioFiles').inputValue(), '');
    });
    await run('Bytes de audio sao preservados sem recompactacao', async () => {
      for (const item of (await state()).audios) assert.equal(crypto.createHash('sha256').update(Buffer.from(item.dataUrl.split(',')[1], 'base64')).digest('hex'), originalHash);
    });
    await run('Arrastar varios audios acrescenta sem substituir os anteriores', async () => {
      await drop(['arrastado1.wav', 'arrastado2.wav']); assert.deepEqual(await names(), ['primeiro.wav', 'segundo.wav', 'terceiro.wav', 'arrastado1.wav', 'arrastado2.wav']);
      assert.equal(await page.locator('#audioFiles_status').innerText(), '5 áudios');
    });
    await run('Arrastar sobre a lista de audios usa o mesmo destino', async () => {
      await drop(['sobre_lista.wav'], { target: '#audiosList .item-main' }); assert.equal((await names()).at(-1), 'sobre_lista.wav');
    });
    await run('Realce indica destino e desaparece apos soltar', async () => {
      assert.equal(await page.evaluate(({ bytes }) => {
        const transfer = new DataTransfer(); transfer.items.add(new File([new Uint8Array(bytes)], 'teste.wav', { type: 'audio/wav' }));
        const field = document.querySelector('[data-audio-drop]'); field.dispatchEvent(new DragEvent('dragover', { dataTransfer: transfer, cancelable: true, bubbles: true }));
        return field.classList.contains('is-dragging');
      }, { bytes: [...wav] }), true);
      await drop(['realce.wav']); assert.equal(await page.locator('.is-dragging').count(), 0);
    });
    await run('Lote com 50 audios nao remove os ja importados', async () => {
      const before = (await names()).length; await drop(Array.from({ length: 50 }, (_, i) => `lote${i}.wav`)); assert.equal((await names()).length, before + 50);
    });
    await run('Arrastar e selecionar rapidamente preserva ambos os lotes', async () => {
      const before = (await names()).length; await drop(['fila1.wav', 'fila2.wav'], { wait: false });
      await choose(['selecao1.wav', 'selecao2.wav']); assert.equal((await names()).length, before + 4);
      assert.deepEqual((await names()).slice(-4), ['fila1.wav', 'fila2.wav', 'selecao1.wav', 'selecao2.wav']);
    });
    await run('PDF e imagem sao recusados na area de audio', async () => {
      const before = (await names()).length;
      await drop(['documento.pdf'], { type: 'application/pdf' }); assert.equal((await names()).length, before); assert.match(await page.locator('#syncMessage').innerText(), /somente arquivos de áudio/);
      await drop(['imagem.png'], { type: 'image/png', bytes: [...image] }); assert.equal((await names()).length, before);
    });
    await run('Lote misto conserva audios validos e informa os recusados', async () => {
      const before = (await names()).length;
      await page.locator('#audioFiles').setInputFiles([{ name: 'valido.wav', mimeType: 'audio/wav', buffer: wav }, { name: 'invalido.txt', mimeType: 'text/plain', buffer: Buffer.from('nao e audio') }]); await settled();
      assert.equal((await names()).length, before + 1); assert.equal((await names()).at(-1), 'valido.wav'); assert.match(await page.locator('#syncMessage').innerText(), /Alguns áudios não foram importados/);
    });
    await run('Limite de 100 MB recusa o arquivo antes da leitura', async () => {
      const before = (await names()).length;
      await page.evaluate(() => {
        const file = new File(['fixture de tamanho simulado'], 'grande.wav', { type: 'audio/wav' }); Object.defineProperty(file, 'size', { value: 101 * 1024 ** 2 });
        const transfer = new DataTransfer(); transfer.items.add(file); document.querySelector('[data-audio-drop]').dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, cancelable: true, bubbles: true }));
      }); await settled(); assert.equal((await names()).length, before); assert.match(await page.locator('#syncMessage').innerText(), /limite de 100 MB/);
    });
    await run('Falha ao ler um arquivo preserva os demais audios', async () => {
      await page.evaluate(() => { window.savedReadRawFile = readRawFile; readRawFile = (file) => file.name === 'falha.wav' ? Promise.reject(new Error('Falha de leitura simulada')) : window.savedReadRawFile(file); });
      const before = (await names()).length; await drop(['falha.wav', 'apos_falha.wav']); assert.equal((await names()).length, before + 1); assert.equal((await names()).at(-1), 'apos_falha.wav');
      await page.evaluate(() => { readRawFile = window.savedReadRawFile; });
    });
    await run('Cancelar selecao de arquivos nao apaga audios', async () => {
      const before = await names(); await page.locator('#audioFiles').setInputFiles([]); await settled(); assert.deepEqual(await names(), before);
    });
    await run('Importacao de audio bloqueia exportar limpar e sair prematuramente', async () => {
      await page.evaluate(() => { window.savedReadRawFile = readRawFile; readRawFile = async (file) => { await new Promise((resolve) => { window.releaseAudio = resolve; }); return window.savedReadRawFile(file); }; });
      await drop(['pendente.wav'], { wait: false }); await page.waitForFunction(() => typeof window.releaseAudio === 'function');
      assert.equal(await page.locator('[data-audio-drop]').getAttribute('aria-busy'), 'true');
      await page.locator('#exportBtn').click(); assert.match(await page.locator('#syncMessage').innerText(), /antes de exportar/);
      await page.locator('#clearBtn').click(); assert.match(await page.locator('#syncMessage').innerText(), /antes de limpar/);
      assert.equal(await page.evaluate(() => { const event = new Event('beforeunload', { cancelable: true }); window.dispatchEvent(event); return event.defaultPrevented; }), true);
      await page.evaluate(() => { readRawFile = window.savedReadRawFile; window.releaseAudio(); }); await settled(); assert.equal(await page.locator('[data-audio-drop]').getAttribute('aria-busy'), 'false');
    });
    await run('Fotos e audios compartilham fila sem misturar destinos', async () => {
      const beforeAudio = (await names()).length, beforePhoto = (await state()).evidencias.fotos_instalacao.length;
      await drop(['audio_fila.wav'], { wait: false }); await drop(['foto_fila.png'], { target: '[data-photo-drop="fotos_instalacao"]', type: 'image/png', bytes: [...image] });
      assert.equal((await names()).length, beforeAudio + 1); assert.equal((await state()).evidencias.fotos_instalacao.length, beforePhoto + 1);
    });
    await run('Pacote JSON contem todos os audios com bytes intactos', async () => {
      const actual = await state(); const packed = await page.evaluate(() => JSON.parse(packageTextSync()));
      assert.deepEqual(packed.audios, actual.audios); assert.equal(packed.audios[0].size, wav.length);
    });
    await run('Reabrir mantem nomes e bytes dos audios e as fotos', async () => {
      const before = await state(); await page.evaluate(() => saveDraftNow()); await page.reload(); await ready();
      assert.deepEqual((await state()).audios, before.audios); assert.deepEqual((await state()).evidencias, before.evidencias);
      assert.equal(await page.locator('#audiosList audio').count(), before.audios.length);
    });
    await run('Audio WAV sintetico permanece reproduzivel', async () => {
      await page.waitForFunction(() => Number.isFinite(document.querySelector('#audiosList audio')?.duration) && document.querySelector('#audiosList audio').duration > 0);
    });
    await run('Desktop celular e tablet mantem controles dentro da tela', async () => {
      for (const width of [320, 390, 768, 1440]) {
        await page.setViewportSize({ width, height: width < 500 ? 844 : 1000 }); await page.locator('[data-audio-drop] .upload-control').scrollIntoViewIfNeeded();
        assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), `Overflow em ${width}`);
        assert.equal(await page.locator('.audio-drop-hint').isVisible(), width > 700);
        await page.screenshot({ path: path.join(out, `audios-${width}.png`) });
      }
    });
    await run('Importar varios audios funciona sem rede na pagina carregada', async () => {
      const before = (await names()).length; await context.setOffline(true); await choose(['offline1.wav', 'offline2.wav']); assert.equal((await names()).length, before + 2); await context.setOffline(false);
    });
    await run('Texto arrastado nao e tratado como arquivo de audio', async () => {
      const prevented = await page.evaluate(() => {
        const transfer = new DataTransfer(); transfer.setData('text/plain', 'texto'); const event = new DragEvent('drop', { dataTransfer: transfer, bubbles: true, cancelable: true }); document.querySelector('[data-audio-drop]').dispatchEvent(event); return event.defaultPrevented;
      }); assert.equal(prevented, false);
    });
    await run('Nomes com HTML aparecem somente como texto', async () => {
      await choose(['<img src=x onerror=alert(1)>.wav']); assert.equal(await page.locator('#audiosList img').count(), 0); assert.ok((await names()).at(-1).includes('<img'));
    });
    await run('Sem erros JavaScript no fluxo completo', async () => assert.deepEqual(errors, []));
  } finally {
    fs.writeFileSync(path.join(out, 'resultados.json'), JSON.stringify({ results, errors }, null, 2)); await browser.close();
  }
  console.log(`${results.filter((item) => item.passed).length}/${results.length} testes aprovados`);
})().catch((error) => { console.error(error); process.exitCode = 1; });
