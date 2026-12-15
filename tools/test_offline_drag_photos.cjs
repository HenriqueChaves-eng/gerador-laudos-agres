const { chromium } = require('C:/Users/henrique.chaves/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname, '..');
const out = path.join(root, 'teste_offline_arrastar_fotos');
const url = process.env.AGRES_OFFLINE_TEST_URL || 'http://127.0.0.1:8780/';
fs.mkdirSync(out, { recursive: true });
const bytes = [...fs.readFileSync(path.join(root, 'assets', 'logo_agres.png'))];
const results = [], errors = [];

(async () => {
  const browser = await chromium.launch({ executablePath: 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', headless: true });
  const context = await browser.newContext({ viewport: { width: 1440, height: 1000 }, serviceWorkers: 'block', acceptDownloads: true });
  const page = await context.newPage(); page.setDefaultTimeout(20000);
  page.on('pageerror', (error) => errors.push(error.message));
  const run = async (name, fn) => {
    try { await fn(); results.push({ name, passed: true }); console.log('OK ' + name); }
    catch (error) { results.push({ name, passed: false, error: error.stack }); await page.screenshot({ path: path.join(out, 'falha.png') }); throw error; }
  };
  const ready = () => page.waitForFunction(() => typeof db !== 'undefined' && document.querySelectorAll('[data-photo-drop]').length === 8 && typeof draft !== 'undefined');
  const settled = () => page.waitForFunction(() => photoImportsPending === 0);
  const state = () => page.evaluate(() => structuredClone(draft));
  const count = async (key) => {
    const data = await state(); return key === 'fotos_atendimento' ? data.fotos_atendimento.length : data.evidencias[key].length;
  };
  const drop = async (key, names, { invalid = [], corrupt = [], wait = true } = {}) => {
    await page.evaluate(({ key, names, bytes, invalid, corrupt }) => {
      const transfer = new DataTransfer();
      for (const name of names) transfer.items.add(new File([invalid.includes(name) || corrupt.includes(name) ? 'conteudo invalido' : new Uint8Array(bytes)], name, { type: invalid.includes(name) ? 'application/pdf' : 'image/png' }));
      const target = key ? document.querySelector(`[data-photo-drop="${key}"]`) : document.querySelector('h1');
      target.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer }));
    }, { key, names, bytes, invalid, corrupt });
    if (wait) await settled();
  };
  const gallery = (key, name) => page.locator(`#${key}`).setInputFiles({ name, mimeType: 'image/png', buffer: Buffer.from(bytes) });
  let firstPhoto;
  try {
    await page.goto(url, { waitUntil: 'networkidle' }); await ready();
    await run('Oito campos de fotos aceitam arrastar sem intranet', async () => {
      assert.equal(await page.locator('[data-photo-drop]').count(), 8);
      assert.equal(await page.locator('[data-intranet-route]').count(), 0);
      assert.equal(await page.locator('[data-photo-drop="fotos_instalacao"] .photo-drop-hint').isVisible(), true);
    });
    await run('Lista de novos tecnicos substitui Caiky por Arnaldo', async () => {
      const names = await page.locator('#tecnico_agres_responsavel option').allTextContents();
      assert.ok(names.includes('Arnaldo Neto')); assert.ok(!names.includes('Caiky Lima'));
      assert.equal(names.length, 14);
      await page.locator('#tecnico_agres_responsavel').selectOption('Arnaldo Neto'); await page.evaluate(() => saveDraftNow());
      assert.equal((await state()).tecnico_agres_responsavel, 'Arnaldo Neto');
    });
    await run('Realce de destino ao arrastar arquivos', async () => {
      const result = await page.evaluate(({ bytes }) => {
        const transfer = new DataTransfer(); transfer.items.add(new File([new Uint8Array(bytes)], 'foto.png', { type: 'image/png' }));
        const target = document.querySelector('[data-photo-drop="fotos_instalacao"]');
        const event = new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: transfer });
        target.dispatchEvent(event); return { prevented: event.defaultPrevented, highlight: target.classList.contains('is-dragging') };
      }, { bytes }); assert.deepEqual(result, { prevented: true, highlight: true });
    });
    await run('Duas fotos sao acrescentadas em Instalacao', async () => {
      await drop('fotos_instalacao', ['instalacao1.png', 'instalacao2.png']); assert.equal(await count('fotos_instalacao'), 2);
      assert.equal(await page.locator('.is-dragging').count(), 0); firstPhoto = (await state()).evidencias.fotos_instalacao[0];
    });
    await run('Novo lote preserva fotos e ordem anteriores', async () => {
      await drop('fotos_instalacao', ['instalacao3.png']);
      const data = await state(); assert.equal(data.evidencias.fotos_instalacao.length, 3); assert.deepEqual(data.evidencias.fotos_instalacao[0], firstPhoto);
    });
    await run('Equipamento configuracoes outros e somente ZIP recebem os destinos corretos', async () => {
      for (const key of ['fotos_equipamento', 'fotos_configuracao', 'fotos_outros', 'fotos_atendimento']) {
        await drop(key, [`${key}.png`]); assert.equal(await count(key), 1);
      }
      assert.equal(await count('fotos_instalacao'), 3);
    });
    await run('Lote com 50 fotos nao substitui as existentes', async () => {
      await drop('fotos_configuracao', Array.from({ length: 50 }, (_, i) => `config${i}.png`)); assert.equal(await count('fotos_configuracao'), 51);
    });
    await run('Dois lotes rapidos entram na fila sem perder imagens', async () => {
      await drop('fotos_outros', ['rapida1.png'], { wait: false }); await drop('fotos_outros', ['rapida2.png']);
      assert.deepEqual((await state()).evidencias.fotos_outros.map((item) => item.originalName), ['fotos_outros.png', 'rapida1.png', 'rapida2.png']);
    });
    await run('Galeria e arrastar usam a mesma fila de importacao', async () => {
      await drop('fotos_outros', ['arrastar.png'], { wait: false }); await gallery('fotos_outros', 'galeria.png'); await settled();
      assert.equal(await count('fotos_outros'), 5); assert.equal(await page.locator('#fotos_outros').inputValue(), '');
    });
    await run('Arquivo PDF e foto corrompida nao entram e nao apagam fotos', async () => {
      await drop('fotos_instalacao', ['documento.pdf', 'quebrada.png', 'valida.png'], { invalid: ['documento.pdf'], corrupt: ['quebrada.png'] });
      assert.equal(await count('fotos_instalacao'), 4); assert.match(await page.locator('#syncMessage').innerText(), /não foram importadas/);
      assert.deepEqual((await state()).evidencias.fotos_instalacao[0], firstPhoto);
    });
    await run('Arquivo acima de 25 MB e recusado sem remover os demais', async () => {
      await page.evaluate(() => {
        const transfer = new DataTransfer(); transfer.items.add(new File([new Uint8Array(26 * 1024 * 1024)], 'pesada.png', { type: 'image/png' }));
        document.querySelector('[data-photo-drop="fotos_instalacao"]').dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer }));
      }); await settled(); assert.equal(await count('fotos_instalacao'), 4); assert.match(await page.locator('#syncMessage').innerText(), /limite/);
    });
    await run('Cabecalho recebe uma foto em cada campo', async () => {
      for (const key of ['info_equip', 'maquina', 'implemento']) { await drop(key, [`${key}.png`]); assert.equal((await state()).cabecalho[key].originalName, `${key}.png`); }
    });
    await run('Multiplas fotos no cabecalho nao descartam a antiga', async () => {
      const original = (await state()).cabecalho.info_equip;
      await drop('info_equip', ['a.png', 'b.png']); assert.deepEqual((await state()).cabecalho.info_equip, original);
      assert.match(await page.locator('#info_equip_status').innerText(), /aceita uma foto/);
    });
    await run('Foto invalida no cabecalho nao substitui a antiga', async () => {
      const original = (await state()).cabecalho.info_equip;
      await drop('info_equip', ['invalida.png'], { corrupt: ['invalida.png'] }); assert.deepEqual((await state()).cabecalho.info_equip, original);
    });
    await run('Substituir foto de cabecalho exige confirmacao', async () => {
      const original = (await state()).cabecalho.info_equip;
      page.once('dialog', (dialog) => dialog.dismiss()); await drop('info_equip', ['nova.png']); assert.deepEqual((await state()).cabecalho.info_equip, original);
      page.once('dialog', (dialog) => dialog.accept()); await drop('info_equip', ['nova.png']); assert.equal((await state()).cabecalho.info_equip.originalName, 'nova.png');
    });
    await run('Galeria do cabecalho mantem importacao normal', async () => {
      page.once('dialog', (dialog) => dialog.accept()); await gallery('maquina', 'maquina_galeria.png'); await settled();
      assert.equal((await state()).cabecalho.maquina.originalName, 'maquina_galeria.png');
    });
    await run('Soltar fora dos campos nao navega nem adiciona fotos', async () => {
      const before = await state(); await drop(null, ['fora.png']); assert.deepEqual((await state()).evidencias, before.evidencias); assert.match(await page.locator('#syncMessage').innerText(), /campos de fotos/); assert.equal(page.url(), url);
    });
    await run('Arrastar texto nao e interceptado como arquivo', async () => {
      const prevented = await page.evaluate(() => {
        const transfer = new DataTransfer(); transfer.setData('text/plain', 'texto');
        const event = new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer });
        document.querySelector('[data-photo-drop="fotos_outros"]').dispatchEvent(event); return event.defaultPrevented;
      }); assert.equal(prevented, false);
    });
    await run('Exportar e limpar aguardam as importacoes pendentes', async () => {
      await page.evaluate(() => { window.originalReadImageFile = readImageFile; readImageFile = async (file) => { await new Promise((resolve) => { window.releasePhoto = resolve; }); return window.originalReadImageFile(file); }; });
      await drop('fotos_instalacao', ['aguardando.png'], { wait: false }); await page.waitForFunction(() => typeof window.releasePhoto === 'function');
      await page.locator('#exportBtn').click(); assert.match(await page.locator('#syncMessage').innerText(), /Aguarde a importação/);
      await page.locator('#clearBtn').click(); assert.match(await page.locator('#syncMessage').innerText(), /antes de limpar/);
      await page.evaluate(() => { readImageFile = window.originalReadImageFile; window.releasePhoto(); }); await settled(); assert.equal(await count('fotos_instalacao'), 5);
    });
    await run('Nome do pacote usa Arnaldo e a data final escolhida', async () => {
      const data = await page.evaluate(() => {
        draft.tecnico_agres_responsavel = 'Arnaldo Neto'; draft.data_atendimento_inicio = '2026-12-10'; draft.data_atendimento_final = '2026-12-15'; setDraftAttendanceTypes(['instalacao']);
        return { name: packageFileName(), package: JSON.parse(packageTextSync()) };
      }); assert.equal(data.name, '20261215_RELATORIO_ATIVIDADES_INSTALACAO_ARNALDO.json'); assert.equal(data.package.tecnico_agres_responsavel, 'Arnaldo Neto');
      await page.evaluate(() => saveDraftNow());
    });
    await run('Reabrir conserva textos nome e imagens salvas', async () => {
      await page.locator('#observacoes').fill('Relato preservado com as fotos.'); await page.evaluate(() => saveDraftNow()); await page.reload(); await ready();
      assert.equal(await count('fotos_configuracao'), 51); assert.equal(await count('fotos_instalacao'), 5); assert.deepEqual((await state()).evidencias.fotos_instalacao[0], firstPhoto);
      assert.equal(await page.locator('#observacoes').inputValue(), 'Relato preservado com as fotos.'); assert.equal(await page.locator('#tecnico_agres_responsavel').inputValue(), 'Arnaldo Neto');
    });
    await run('Tecnico antigo salvo nao e transformado em outra pessoa', async () => {
      await page.evaluate(async () => { draft.tecnico_agres_responsavel = 'Caiky Lima'; await putDraft(); }); await page.reload(); await ready();
      assert.equal(await page.locator('#tecnico_agres_responsavel').inputValue(), 'Caiky Lima'); assert.equal((await state()).tecnico_agres_responsavel, 'Caiky Lima');
      await page.locator('#tecnico_agres_responsavel').selectOption('Arnaldo Neto'); assert.equal(await page.locator('#tecnico_agres_responsavel [data-saved-technician]').count(), 0); await page.evaluate(() => saveDraftNow());
    });
    await run('Camera permanece disponivel sem substituir fotos existentes', async () => {
      const before = await count('fotos_instalacao'); await gallery('fotos_instalacao_camera', 'camera.png'); await settled(); assert.equal(await count('fotos_instalacao'), before + 1);
      assert.equal(await page.locator('#fotos_instalacao_camera').getAttribute('capture'), 'environment');
    });
    await run('Desktop celular e tablet sem extravasar a tela', async () => {
      for (const width of [320, 390, 768, 1440]) {
        await page.setViewportSize({ width, height: width < 500 ? 844 : 1000 }); await page.locator('#fotos_instalacao').locator('xpath=ancestor::div[contains(@class,"field")][1]').scrollIntoViewIfNeeded();
        assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1), `Overflow em ${width}`);
        if (width < 500) assert.equal(await page.locator('[data-photo-drop="fotos_instalacao"] .photo-drop-hint').isVisible(), false);
        await page.screenshot({ path: path.join(out, `fotos-${width}.png`) });
      }
    });
    await run('Edicao de fotos continua sem conexao na pagina carregada', async () => {
      await context.setOffline(true); const before = await count('fotos_outros'); await drop('fotos_outros', ['sem_rede.png']); assert.equal(await count('fotos_outros'), before + 1); await context.setOffline(false);
    });
    await run('Sem erros JavaScript durante o fluxo', async () => assert.deepEqual(errors, []));
  } finally {
    fs.writeFileSync(path.join(out, 'resultados.json'), JSON.stringify({ results, errors }, null, 2)); await browser.close();
  }
  console.log(`${results.filter((item) => item.passed).length}/${results.length} testes aprovados`);
})().catch((error) => { console.error(error); process.exitCode = 1; });
