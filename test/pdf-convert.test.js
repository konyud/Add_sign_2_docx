import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { chmod, mkdir, mkdtemp, readFile, readdir, rm, utimes, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createLibreOfficeEngine } from '../server/libreoffice.js';
import { createMsOfficeEngine, createOfficeOutputParser } from '../server/msoffice.js';
import { localOfficeApi } from '../server/pdf-api.js';
import { conversionLimitMs, convertToPdfs, removeStaleTemp } from '../server/pdf-convert.js';
import { runProcess } from '../server/run-process.js';

const PDF = Buffer.from(`%PDF-1.7\n${'x'.repeat(200)}\n%%EOF\n`);
const input = (id, extension = '.pptx', text = id) => ({ id, extension, buffer: Buffer.from(text) });
const timeout = () => Object.assign(new Error('Превышено время ожидания.'), { code: 'TIMEOUT' });

test('презентациям даётся больше времени, и оно растёт с размером', () => {
  assert.equal(conversionLimitMs('.docx', 0), 180_000);
  assert.equal(conversionLimitMs('.pptx', 0), 360_000);
  assert.ok(conversionLimitMs('.pptx', 50 * 1024 * 1024) > conversionLimitMs('.pptx', 1024));
  assert.equal(conversionLimitMs('.pptx', 1024 ** 4), 1_200_000);
});

test('зависшая презентация не лишает PDF остальные файлы пакета', async () => {
  const runs = [];
  const engine = { name: 'Тест', async run(files) {
    runs.push(files.map((file) => file.id));
    for (const file of files) {
      if (file.id === '0001') return { error: timeout() };
      await writeFile(file.output, PDF);
    }
    return {};
  } };
  const result = await convertToPdfs(['0000', '0001', '0002', '0003'].map((id) => input(id)), engine);
  assert.deepEqual(result.map(({ pdf }) => Boolean(pdf)), [true, false, true, true]);
  assert.match(result[1].error, /Тест не закончил этот файл за 6 мин/);
  assert.deepEqual(runs, [['0000', '0001', '0002', '0003'], ['0002', '0003']]);
});

test('после сбоя программы файлы пробуются по одному, а известная ошибка не повторяется', async () => {
  const runs = [];
  const engine = { name: 'Тест', async run(files) {
    runs.push(files.map((file) => file.id));
    if (files.length > 1) return { failed: new Map([['0000', 'нет Word']]), error: new Error('сбой') };
    if (files[0].id === '0001') return { error: new Error('сбой 0001') };
    await writeFile(files[0].output, PDF);
    return {};
  } };
  const result = await convertToPdfs(['0000', '0001', '0002'].map((id) => input(id)), engine);
  assert.deepEqual(result.map(({ error }) => error), ['нет Word', 'сбой 0001', null]);
  assert.deepEqual(runs, [['0000', '0001', '0002'], ['0001'], ['0002']]);
});

test('старые временные папки приложения удаляются, свежие и чужие остаются', async (t) => {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'stale-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  for (const name of ['docx-sign-pdf-old', 'docx-sign-pdf-new', 'other-old']) {
    await mkdir(path.join(directory, name));
    await writeFile(path.join(directory, name, 'file'), 'x');
    if (name.endsWith('old')) await utimes(path.join(directory, name), new Date(0), new Date(0));
  }
  await removeStaleTemp(directory);
  assert.deepEqual((await readdir(directory)).sort(), ['docx-sign-pdf-new', 'other-old']);
});

test('отсчёт времени начинается заново с каждым готовым файлом', async () => {
  let steps = 0;
  const script = "let n=0;const t=setInterval(()=>{console.log('шаг');if(++n===5){clearInterval(t)}},200)";
  await runProcess(process.execPath, ['-e', script], 700, { checkIntervalMs: 20, onStdout: () => { steps += 1; }, progress: () => steps });
  assert.equal(steps, 5);
  let killed = 0;
  await assert.rejects(
    runProcess(process.execPath, ['-e', 'setInterval(()=>{},1000)'], 150, { checkIntervalMs: 20, onKill: () => { killed += 1; } }),
    { code: 'TIMEOUT' },
  );
  assert.equal(killed, 1);
});

test('LibreOffice: файлы передаются одним запуском, отмена останавливает программу', { skip: process.platform === 'win32' }, async (t) => {
  const directory = await mkdtemp(path.join(os.tmpdir(), 'fake-soffice-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const log = path.join(directory, 'log');
  const executable = path.join(directory, 'soffice');
  await writeFile(executable, `#!${process.execPath}
const fs = require('fs'), path = require('path');
const args = process.argv.slice(2), out = args[args.indexOf('--outdir') + 1];
const files = args.slice(args.indexOf('--outdir') + 2);
fs.appendFileSync(${JSON.stringify(log)}, files.length + '\\n');
for (const file of files) {
  if (fs.readFileSync(file, 'utf8') === 'stuck') { setInterval(() => {}, 1000); break; }
  fs.writeFileSync(path.join(out, path.basename(file).replace(/\\.\\w+$/, '.pdf')), ${JSON.stringify(PDF.toString())});
}
`);
  await chmod(executable, 0o755);
  const engine = createLibreOfficeEngine({ find: async () => ({ available: true, executable }) });
  const result = await convertToPdfs([input('0000'), input('0001', '.docx')], engine);
  assert.ok(result.every(({ pdf }) => pdf.equals(PDF)));
  assert.equal(await readFile(log, 'utf8'), '2\n');

  const controller = new AbortController();
  setTimeout(() => controller.abort(new Error('стоп')), 300);
  await assert.rejects(convertToPdfs([input('0000', '.pptx', 'stuck')], engine, { signal: controller.signal }), /стоп/);
});

test('вывод скрипта Office разбирается, даже если пришёл кусками', () => {
  const parser = createOfficeOutputParser();
  const message = Buffer.from('Файл повреждён').toString('base64');
  const text = `PID|42\r\nSTART|0000\r\nERR|0000|-2147221164|${message}\r\nSTART|0001\r\nOK|0001\r\n`;
  for (const part of text.match(/[\s\S]{1,7}/g)) parser.push(part);
  assert.deepEqual(parser.state.pids, ['42']);
  assert.equal(parser.state.steps, 4);
  assert.equal(parser.state.failed.get('0000').code, '0x80040154');
});

test('Microsoft Office: зависший процесс закрывается, остальные файлы готовы', async () => {
  const killed = [];
  let killing = false;
  const lists = [];
  const engine = createMsOfficeEngine({
    platform: 'win32',
    registered: async (progId) => progId === 'PowerPoint.Application',
    async kill(pids) {
      killing = true;
      killed.push(...pids);
      await new Promise((resolve) => { setTimeout(resolve, 50); });
      killing = false;
    },
    async run(command, args, limit, { env, onStdout, onKill }) {
      assert.equal(command, 'powershell.exe');
      assert.equal(killing, false, 'новый запуск ждёт закрытия прошлого Office');
      const jobs = (await readFile(env.SIGN_OFFICE_JOBS, 'utf8')).split('\r\n').map((line) => line.split('|'));
      lists.push(jobs.map(([id, kind]) => `${id} ${kind}`));
      onStdout('PID|77\r\n');
      for (const [id, kind, source, target] of jobs) {
        onStdout(`START|${id}\r\n`);
        if (kind === 'word') { onStdout(`ERR|${id}|-2147221164|\r\n`); continue; }
        if (await readFile(source, 'utf8') === 'stuck') { onKill(); throw timeout(); }
        await writeFile(target, PDF);
        onStdout(`OK|${id}\r\n`);
      }
      return { stdout: '', stderr: '' };
    },
  });
  const found = await engine.detect();
  assert.deepEqual([found.word, found.powerPoint], [false, true]);
  assert.match(found.hint, /Microsoft Word/);
  const result = await convertToPdfs([input('0000', '.docx'), input('0001', '.pptx', 'stuck'), input('0002', '.ppt')], engine);
  assert.match(result[0].error, /Word не установлен/);
  assert.match(result[1].error, /Microsoft Office не закончил/);
  assert.ok(result[2].pdf);
  assert.deepEqual(killed, ['77']);
  assert.deepEqual(lists, [['0000 word', '0001 powerpoint', '0002 powerpoint'], ['0002 powerpoint']]);
});

test('Microsoft Office недоступен вне Windows и по сети', async (t) => {
  assert.equal((await createMsOfficeEngine({ platform: 'linux' }).detect()).word, false);

  const engine = (name) => ({
    name,
    detect: async () => ({ word: true, powerPoint: true, hint: null }),
    run: async (files) => { for (const file of files) await writeFile(file.output, PDF); return {}; },
  });
  let handler;
  const plugin = localOfficeApi({ engines: { libreoffice: engine('LibreOffice'), msoffice: engine('Microsoft Office') } });
  plugin.configureServer({ middlewares: { use: (handle) => { handler = handle; } } });
  const server = createServer((request, response) => handler(request, response, () => response.writeHead(404).end()));
  await new Promise((resolve) => { server.listen(0, '127.0.0.1', resolve); });
  t.after(() => server.close());
  const base = `http://127.0.0.1:${server.address().port}`;
  const convert = (id, origin) => fetch(`${base}/api/convert-to-pdf?engine=${id}&filename=a.pptx`, { method: 'POST', body: 'x', headers: { origin } });

  const capabilities = await (await fetch(`${base}/api/capabilities`)).json();
  assert.equal(capabilities.engines.msoffice.powerPoint, true);
  const ready = await convert('msoffice', base);
  assert.equal(ready.status, 200);
  assert.equal(ready.headers.get('x-conversion-engine'), 'Microsoft Office');
  assert.ok(Buffer.from(await ready.arrayBuffer()).equals(PDF));
  assert.equal((await convert('msoffice', 'http://evil.example')).status, 400);
  assert.equal((await convert('toString', base)).status, 400);
  assert.equal((await convert('libreoffice', base)).headers.get('x-conversion-engine'), 'LibreOffice');
  assert.deepEqual((await readdir(os.tmpdir())).filter((name) => name.startsWith('docx-sign-pdf-')), []);
});
