import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer, request as httpRequest } from 'node:http';
import { mkdir, mkdtemp, readFile, readdir, rename, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { explainUnknownError, parseProbeOutput } from '../server/windows-error.js';
import {
  checkOutputFolder,
  cleanFolderPath,
  createOutputFolder,
  createOutputFolderApi,
  describeMissingFolder,
  isTrustedLocalRequest,
  listFolders,
  resolveOutputPath,
  writeOutputFile,
} from '../server/output-folder.js';

async function sandbox(t) {
  const root = await mkdtemp(path.join(os.tmpdir(), 'output-folder-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  return root;
}

test('creates a new result folder next to the source and never reuses an old one', async (t) => {
  const root = await sandbox(t);
  await mkdir(path.join(root, 'Архив'));
  assert.equal((await createOutputFolder(root, 'Архив')).folder, path.join(root, 'Архив_доб'));
  assert.equal((await createOutputFolder(`"${root}"`, 'Архив')).folder, path.join(root, 'Архив_доб (2)'));
  // Вставили путь к самой исходной папке — результат рядом с ней, а не внутри.
  assert.equal((await createOutputFolder(path.join(root, 'Архив'), 'Архив')).folder, path.join(root, 'Архив_доб (3)'));
  assert.deepEqual(await readdir(path.join(root, 'Архив')), []);
});

test('lists only folders for the result folder picker', async (t) => {
  const root = await sandbox(t);
  for (const name of ['Том 10', 'Том 2', '.git', '$RECYCLE.BIN']) await mkdir(path.join(root, name));
  await writeFile(path.join(root, 'акт.docx'), 'x');
  const listing = await listFolders(`"${root}"`);
  assert.equal(listing.path, root);
  assert.equal(listing.parent, path.dirname(root));
  assert.deepEqual(listing.folders, [
    { name: 'Том 2', path: path.join(root, 'Том 2') },
    { name: 'Том 10', path: path.join(root, 'Том 10') },
  ]);
  assert.equal((await listFolders('')).path, os.homedir());
  assert.equal((await listFolders(path.parse(root).root)).parent, null, 'выше корня диска не подняться');
  await assert.rejects(listFolders('Документы'), /полный путь/);
  await assert.rejects(listFolders(path.join(root, 'нет')), /Папка не найдена/);
  await assert.rejects(listFolders(path.join(root, 'акт.docx')), /Папка не найдена/);
});

test('explains a wrong folder path', async (t) => {
  const root = await sandbox(t);
  await assert.rejects(createOutputFolder('Документы', 'Архив'), /полный путь/);
  await assert.rejects(createOutputFolder('', 'Архив'), /полный путь/);
  await assert.rejects(createOutputFolder(path.join(root, 'нет'), 'Архив'), /Папка не найдена/);
  assert.equal(cleanFolderPath('  "D:\\Проекты\\Документы"  '), 'D:\\Проекты\\Документы');
});

test('keeps every written file inside the result folder', () => {
  const folder = path.resolve('/result');
  assert.equal(resolveOutputPath(folder, '01-03/01-03-03/акт.pdf'), path.join(folder, '01-03', '01-03-03', 'акт.pdf'));
  for (const unsafe of ['../акт.pdf', '01/../../акт.pdf', '..\\акт.pdf', '/etc/акт.pdf', 'C:\\акт.pdf', 'акт.pdf:скрытый.pdf', '', null]) {
    assert.throws(() => resolveOutputPath(folder, unsafe), /относительный путь/, String(unsafe));
  }
  assert.throws(() => resolveOutputPath(folder, 'run.bat'), /только DOCX, PDF и CSV/);
});

test('retries a busy file and reports the system error code when it stays blocked', async (t) => {
  const root = await sandbox(t);
  const bytes = Buffer.from('готово');
  let calls = 0;
  const busyTwice = async (target, data) => {
    calls += 1;
    if (calls < 3) throw Object.assign(new Error('busy'), { code: 'EBUSY' });
    await writeFile(target, data);
  };
  const target = await writeOutputFile(root, '01/акт.pdf', bytes, { retryDelayMs: 1, write: busyTwice });
  assert.equal(calls, 3);
  assert.deepEqual(await readFile(target), bytes);

  const blocked = async () => { throw Object.assign(new Error('unknown error'), { code: 'UNKNOWN' }); };
  await assert.rejects(writeOutputFile(root, 'б.pdf', bytes, { retryDelayMs: 1, write: blocked }), /код UNKNOWN/);
  await assert.rejects(stat(path.join(root, 'б.pdf')), { code: 'ENOENT' });
});

test('checks the result folder before processing and leaves nothing behind', async (t) => {
  const root = await sandbox(t);
  const good = path.join(root, 'А_доб');
  await mkdir(good);
  await checkOutputFolder(good);
  assert.deepEqual(await readdir(good), []);

  const bad = path.join(root, 'Б_доб');
  await mkdir(bad);
  const write = async () => { throw Object.assign(new Error('unknown error'), { code: 'UNKNOWN', syscall: 'open' }); };
  const explain = async () => 'Ответ Windows: ошибка 362 — поставщик облачных файлов не запущен.';
  await assert.rejects(checkOutputFolder(bad, { retryDelayMs: 1, write, explain }), /код UNKNOWN, шаг «создание файла».*ошибка 362/);
  await assert.rejects(stat(bad), { code: 'ENOENT' });
});

test('waits for a disk that disappeared and says what is missing if it never returns', async (t) => {
  const root = await sandbox(t);
  const disk = path.join(root, 'диск');
  const away = path.join(root, 'отключён');
  const folder = path.join(disk, 'А_доб');
  await mkdir(folder, { recursive: true });
  const bytes = Buffer.from('готово');
  let dropped = false;
  const dropOnce = async (target, data) => {
    if (!dropped) {
      dropped = true;
      await rename(disk, away);
      setTimeout(() => { void rename(away, disk); }, 60);
      throw Object.assign(new Error('no such file'), { code: 'ENOENT', syscall: 'open' });
    }
    await writeFile(target, data);
  };
  const quick = { retryDelayMs: 1, folderPollMs: 10, folderWaitMs: 2000 };
  const target = await writeOutputFile(folder, '01-08/01-08-03/акт.pdf', bytes, { ...quick, write: dropOnce });
  assert.deepEqual(await readFile(target), bytes);
  assert.equal(await describeMissingFolder(folder), '');

  const dropForever = async () => {
    await rename(disk, away);
    throw Object.assign(new Error('no such file'), { code: 'ENOENT', syscall: 'open' });
  };
  const explain = () => assert.fail('причина уже известна');
  await assert.rejects(
    writeOutputFile(folder, 'б.pdf', bytes, { ...quick, folderWaitMs: 30, write: dropForever, explain }),
    (error) => error.message.includes('пропала во время работы') && error.message.includes(`только «${root}»`),
  );
});

test('recovers the Windows error code that Node.js reports as UNKNOWN', async () => {
  const text = Buffer.from('Файл заражён вирусом.\r\n').toString('base64');
  const hresult = 0x80070000 + 225 - 2 ** 32;
  assert.deepEqual(parseProbeOutput(`${hresult}|${text}\r\n`), { ok: false, code: '225', message: 'Файл заражён вирусом.' });
  assert.equal(parseProbeOutput(`${0x80131620 - 2 ** 32}|${text}`).code, '0x80131620');
  assert.equal(parseProbeOutput('не то'), null);

  const kinds = [];
  const ask = (error, target, output) => explainUnknownError(error, target, {
    platform: 'win32',
    run: async (_, kind) => { kinds.push(kind); return output; },
  });
  const unknown = { code: 'UNKNOWN', syscall: 'open' };
  assert.equal(await ask(unknown, 'D:\\а.pdf', `${hresult}|${text}`), 'Ответ Windows: ошибка 225 — Файл заражён вирусом.');
  assert.match(await ask({ ...unknown, syscall: 'mkdir' }, 'D:\\а', 'OK'), /отказ временный либо защита/);
  assert.equal(await ask(unknown, 'D:\\а.pdf', ''), '', 'PowerShell недоступен');
  assert.deepEqual(kinds, ['file', 'mkdir', 'file']);
  assert.equal(await ask({ code: 'EPERM' }, 'D:\\а.pdf', 'OK'), '');
  assert.match(await ask(unknown, `D:\\${'а'.repeat(260)}`, 'OK'), /Длина пути — 263/);
  assert.equal(kinds.length, 3, 'без лишних запусков');
});

test('trusts only the app page opened on this computer', () => {
  const request = (remoteAddress, headers) => ({ socket: { remoteAddress }, headers });
  const own = { host: 'localhost:5173', origin: 'http://localhost:5173' };
  assert.equal(isTrustedLocalRequest(request('127.0.0.1', own)), true);
  assert.equal(isTrustedLocalRequest(request('::1', { host: '[::1]:5173', origin: 'http://[::1]:5173' })), true);
  assert.equal(isTrustedLocalRequest(request('192.168.1.7', own)), false, 'другой компьютер в сети');
  assert.equal(isTrustedLocalRequest(request('127.0.0.1', { ...own, origin: 'https://evil.example' })), false, 'чужой сайт');
  assert.equal(isTrustedLocalRequest(request('127.0.0.1', { ...own, origin: 'http://localhost:9999' })), false, 'другое локальное приложение');
  assert.equal(isTrustedLocalRequest(request('127.0.0.1', { host: 'evil.example:5173', origin: 'http://evil.example:5173' })), false, 'подмена DNS');
  assert.equal(isTrustedLocalRequest(request('127.0.0.1', { host: 'localhost:5173' })), false, 'без Origin');
});

test('writes files over HTTP and refuses foreign pages and unknown folders', async (t) => {
  const root = await sandbox(t);
  const api = createOutputFolderApi();
  const server = createServer(async (request, response) => {
    if (!(await api(request, response, new URL(request.url, 'http://localhost')))) response.end('next');
  });
  await new Promise((resolve) => { server.listen(0, '127.0.0.1', resolve); });
  t.after(() => server.close());
  const { port } = server.address();
  const own = `http://127.0.0.1:${port}`;
  const post = (url, headers, body) => new Promise((resolve, reject) => {
    const request = httpRequest(`${own}${url}`, { method: 'POST', headers }, async (response) => {
      let text = '';
      for await (const chunk of response) text += chunk;
      resolve({ status: response.statusCode, headers: response.headers, body: JSON.parse(text) });
    });
    request.on('error', reject);
    request.end(body);
  });

  const input = JSON.stringify({ parent: root, source: 'Архив' });
  assert.equal((await post('/api/output/open', { origin: 'https://evil.example' }, input)).status, 403);
  assert.deepEqual(await readdir(root), [], 'чужая страница ничего не создала');

  assert.equal((await post('/api/output/browse', { origin: 'https://evil.example' }, JSON.stringify({ path: root }))).status, 403);
  assert.equal((await post('/api/output/browse', { origin: own }, JSON.stringify({ path: root }))).body.path, root);

  const opened = await post('/api/output/open', { origin: own }, input);
  assert.equal(opened.status, 200);
  assert.equal(opened.headers['access-control-allow-origin'], undefined);
  const headers = { origin: own, 'x-output-token': opened.body.token };
  const file = `/api/output/file?path=${encodeURIComponent('01-03/01-03-03/акт.pdf')}`;
  assert.equal((await post(file, headers, 'PDF')).status, 200);
  assert.equal(await readFile(path.join(root, 'Архив_доб', '01-03', '01-03-03', 'акт.pdf'), 'utf8'), 'PDF');

  assert.equal((await post(file, { origin: own, 'x-output-token': 'нет'.length }, 'PDF')).status, 410);
  assert.equal((await post(`/api/output/file?path=${encodeURIComponent('../акт.pdf')}`, headers, 'PDF')).status, 400);
});
