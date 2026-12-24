import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer, request as httpRequest } from 'node:http';
import { createHash, randomBytes } from 'node:crypto';
import { mkdir, mkdtemp, open, readFile, readdir, rename, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { explainUnknownError, parseProbeOutput } from '../server/windows-error.js';
import { verifyWritten, WRITE_METHODS, writeInChunks } from '../server/write-methods.js';
import {
  checkOutputFolder,
  cleanFolderPath,
  createOutputFolder,
  createOutputFolderApi,
  describeMissingFolder,
  findChangedFiles,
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
  const target = await writeOutputFile(root, '01/акт.pdf', bytes, { retryDelayMs: 1, methods: [busyTwice] });
  assert.equal(calls, 3);
  assert.deepEqual(await readFile(target), bytes);

  const blocked = async () => { throw Object.assign(new Error('unknown error'), { code: 'UNKNOWN' }); };
  await assert.rejects(writeOutputFile(root, 'б.pdf', bytes, { retryDelayMs: 1, methods: [blocked] }), /код UNKNOWN/);
  await assert.rejects(stat(path.join(root, 'б.pdf')), { code: 'ENOENT' });
});

test('checks the result folder before processing and leaves nothing behind', async (t) => {
  const root = await sandbox(t);
  const good = path.join(root, 'А_доб');
  await mkdir(good);
  await checkOutputFolder(good);
  assert.deepEqual(await readdir(good), []);

  const sealed = path.join(root, 'В_доб');
  await mkdir(sealed);
  const findUnreadable = async ([file]) => new Map([[file.target, 'другая программа видит в нём не то']]);
  await assert.rejects(checkOutputFolder(sealed, { findUnreadable }), /не откроются.*видит в нём не то/);
  await assert.rejects(stat(sealed), { code: 'ENOENT' });

  const bad = path.join(root, 'Б_доб');
  await mkdir(bad);
  const write = async () => { throw Object.assign(new Error('unknown error'), { code: 'UNKNOWN', syscall: 'open' }); };
  const explain = async () => 'Ответ Windows: ошибка 362 — поставщик облачных файлов не запущен.';
  await assert.rejects(checkOutputFolder(bad, { retryDelayMs: 1, methods: [write], explain }), /код UNKNOWN, шаг «создание файла».*ошибка 362/);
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
  const target = await writeOutputFile(folder, '01-08/01-08-03/акт.pdf', bytes, { ...quick, methods: [dropOnce] });
  assert.deepEqual(await readFile(target), bytes);
  assert.equal(await describeMissingFolder(folder), '');

  const dropForever = async () => {
    await rename(disk, away);
    throw Object.assign(new Error('no such file'), { code: 'ENOENT', syscall: 'open' });
  };
  const explain = () => assert.fail('причина уже известна');
  await assert.rejects(
    writeOutputFile(folder, 'б.pdf', bytes, { ...quick, folderWaitMs: 30, methods: [dropForever], explain }),
    (error) => error.message.includes('пропала во время работы') && error.message.includes(`только «${root}»`),
  );
});

test('switches to another way of writing and remembers the one that worked', async (t) => {
  const root = await sandbox(t);
  const bytes = Buffer.from('готово');
  const used = [];
  const refuse = async (target) => {
    used.push('целиком');
    await writeFile(target, bytes.subarray(0, 4));
    throw Object.assign(new Error('unknown error'), { code: 'UNKNOWN', syscall: 'write' });
  };
  const works = async (target, data) => { used.push('порциями'); await writeFile(target, data); };
  const options = { retryDelayMs: 1, methods: [refuse, works], memory: { method: 0 } };
  await writeOutputFile(root, 'а.pdf', bytes, options);
  await writeOutputFile(root, 'б.pdf', bytes, { ...options, attempts: 1 });
  assert.deepEqual(used, ['целиком', 'порциями', 'порциями']);
  assert.deepEqual(await readFile(path.join(root, 'а.pdf')), bytes);

  await assert.rejects(
    writeOutputFile(root, 'в.pdf', Buffer.alloc(3000), { retryDelayMs: 1, methods: [refuse], explain: async () => '' }),
    /шаг «запись данных».*Записалось 0 из 3 КБ/,
  );
});

test('does not accept a file that the disk stored damaged', async (t) => {
  const root = await sandbox(t);
  const target = path.join(root, 'а.pdf');
  const bytes = Buffer.from('%PDF-1.7 содержимое');
  await writeFile(target, bytes);
  await verifyWritten(target, bytes);

  // Размер верный, а вместо данных нули: прежняя проверка такое пропускала.
  const zeros = Buffer.concat([bytes.subarray(0, 8), Buffer.alloc(bytes.length - 8)]);
  await writeFile(target, zeros);
  await assert.rejects(verifyWritten(target, bytes), (error) => error.code === 'EDAMAGED' && /первые 8, дальше одни нули/.test(error.details));

  const damaging = async (file) => writeFile(file, zeros);
  const good = async (file, data) => writeFile(file, data);
  const saved = await writeOutputFile(root, 'б.pdf', bytes, { retryDelayMs: 1, methods: [damaging, good] });
  assert.deepEqual(await readFile(saved), bytes);
  await assert.rejects(
    writeOutputFile(root, 'в.pdf', bytes, { retryDelayMs: 1, methods: [damaging], explain: async () => '' }),
    /сохранил его повреждённым.*одни нули/,
  );
  await assert.rejects(stat(path.join(root, 'в.pdf')), { code: 'ENOENT' }, 'повреждённый файл не остаётся в папке');
});

test('finds files that were changed after they had been written', async (t) => {
  const root = await sandbox(t);
  const hash = (text) => createHash('sha256').update(text).digest('hex');
  for (const name of ['а.pdf', 'б.pdf']) await writeFile(path.join(root, name), name);
  const fingerprints = new Map([['а.pdf', hash('а.pdf')], ['б.pdf', hash('другое')], ['в.pdf', hash('в.pdf')]]);
  const damaged = [
    { path: 'б.pdf', reason: 'содержимое изменилось после записи' },
    { path: 'в.pdf', reason: 'не читается (код ENOENT)' },
  ];
  assert.deepEqual(await findChangedFiles(root, fingerprints, { findUnreadable: async () => null }), { checked: 3, changed: damaged, outside: false });
  // Приложение видит «а.pdf» целым, а другая программа — нет.
  const findUnreadable = async (files) => new Map(files.map((file) => [file.target, 'зашифрован']));
  assert.deepEqual(await findChangedFiles(root, fingerprints, { findUnreadable }), {
    checked: 3, changed: [...damaged, { path: 'а.pdf', reason: 'зашифрован' }], outside: true,
  });
});

test('every way of writing stores the same bytes', async (t) => {
  const root = await sandbox(t);
  const bytes = randomBytes(1_300_001);
  for (const [index, method] of WRITE_METHODS.entries()) {
    const target = path.join(root, `${index}.pdf`);
    await method(target, bytes);
    assert.ok(bytes.equals(await readFile(target)), `способ ${index}`);
  }
});

test('continues a chunked write from the place where the disk failed', async (t) => {
  const root = await sandbox(t);
  const target = path.join(root, 'а.pdf');
  const bytes = randomBytes(10_000);
  const offsets = [];
  const flaky = (failAt, times) => async (...args) => {
    const file = await open(...args);
    let left = times;
    return {
      write: async (data, from, length, position) => {
        offsets.push(position);
        if (position === failAt && left > 0) {
          left -= 1;
          throw Object.assign(new Error('unknown error'), { code: 'UNKNOWN', syscall: 'write' });
        }
        return file.write(data, from, length, position);
      },
      close: () => file.close(),
    };
  };
  await writeInChunks(target, bytes, 4096, { openFile: flaky(4096, 2), retryMs: 1 });
  assert.deepEqual(offsets, [0, 4096, 4096, 4096, 8192]);
  assert.ok(bytes.equals(await readFile(target)));
  await assert.rejects(writeInChunks(target, bytes, 4096, { openFile: flaky(4096, 3), retryMs: 1 }), { code: 'UNKNOWN' });
});

test('recovers the Windows error code that Node.js reports as UNKNOWN', async () => {
  const text = Buffer.from('Файл заражён вирусом.\r\n').toString('base64');
  const failed = `DRIVE|Network|NTFS|1610612736\r\n${0x80070000 + 225 - 2 ** 32}|${text}\r\n`;
  assert.deepEqual(parseProbeOutput(failed), { ok: false, code: '225', message: 'Файл заражён вирусом.', drive: 'сетевой диск, NTFS, свободно 1,5 ГБ' });
  assert.equal(parseProbeOutput(`DRIVE|||\n${0x80131620 - 2 ** 32}|${text}`).code, '0x80131620');
  assert.deepEqual(parseProbeOutput('DRIVE|||\r\nOK'), { ok: true, drive: '' });
  assert.equal(parseProbeOutput('DRIVE|Fixed|NTFS|1'), null);
  assert.equal(parseProbeOutput(''), null);

  const bytes = Buffer.from('настоящий документ');
  const seen = [];
  const ask = (error, target, output) => explainUnknownError(error, target, bytes, {
    platform: 'win32',
    run: async (_, source) => { seen.push(source && await readFile(source, 'utf8')); return output; },
  });
  const unknown = { code: 'UNKNOWN', syscall: 'write' };
  assert.equal(await ask(unknown, 'Z:\\а.pdf', failed), 'Ответ Windows: ошибка 225 — Файл заражён вирусом. Путь: Z:\\а.pdf (сетевой диск, NTFS, свободно 1,5 ГБ).');
  assert.match(await ask({ ...unknown, syscall: 'mkdir' }, 'Z:\\а', 'DRIVE|||\nOK'), /отказ временный либо защита/);
  assert.equal(await ask(unknown, 'Z:\\а.pdf', ''), 'Путь: Z:\\а.pdf.', 'PowerShell недоступен');
  assert.deepEqual(seen, ['настоящий документ', '', 'настоящий документ'], 'проверяется то же содержимое');
  assert.equal(await ask({ code: 'EPERM' }, 'Z:\\а.pdf', 'OK'), '');
  assert.match(await ask(unknown, `Z:\\${'а'.repeat(260)}`, 'OK'), /Длина пути — 263/);
  assert.equal(seen.length, 3, 'без лишних запусков');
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

  assert.deepEqual((await post('/api/output/verify', headers)).body, { checked: 1, changed: [], outside: false });
  assert.equal((await post(file, { origin: own, 'x-output-token': 'нет'.length }, 'PDF')).status, 410);
  assert.equal((await post(`/api/output/file?path=${encodeURIComponent('../акт.pdf')}`, headers, 'PDF')).status, 400);
});
