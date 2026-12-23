import test from 'node:test';
import assert from 'node:assert/strict';
import {
  describeSaveError,
  isTransientSaveError,
  reserveUniqueFilePath,
  siblingOutputFolderName,
  SAVE_STAGE,
  writeFileToDirectory,
} from '../src/output.js';

function stateChangedError() {
  return Object.assign(
    new Error('An operation that depends on state cached in an interface object was made but the state had changed since it was read from disk.'),
    { name: 'InvalidStateError' },
  );
}

/**
 * Мок FileSystemDirectoryHandle. Настройки сбоев живут на уровне директории
 * (failures: имя → сколько раз createWritable упадёт; swallow: имена, чья
 * запись «проглатывается»), поэтому они переживают удаление пустой заглушки.
 * movable: у файлов есть move(), как в Chrome 111+; moveError — чем он отказывает.
 */
function fakeDirectory({ movable = false, moveError = null } = {}) {
  const directories = new Map();
  const files = new Map();
  const failures = new Map();
  const swallow = new Set();
  return {
    directories,
    files,
    failures,
    swallow,
    async getDirectoryHandle(name, options = {}) {
      if (!directories.has(name)) {
        if (!options.create) throw Object.assign(new Error('Not found'), { name: 'NotFoundError' });
        directories.set(name, fakeDirectory({ movable, moveError }));
      }
      return directories.get(name);
    },
    async getFileHandle(name, options = {}) {
      if (!files.has(name)) {
        if (!options.create) throw Object.assign(new Error('Not found'), { name: 'NotFoundError' });
        files.set(name, { bytes: null });
      }
      const entry = files.get(name);
      return {
        ...(movable && {
          async move(directory, newName) {
            if (moveError) throw moveError;
            files.delete(name);
            directory.files.set(newName, entry);
          },
        }),
        async getFile() {
          return { size: entry.bytes ? entry.bytes.length : 0 };
        },
        async createWritable() {
          if ((failures.get(name) || 0) > 0) {
            failures.set(name, failures.get(name) - 1);
            throw stateChangedError();
          }
          let pendingBytes;
          return {
            async write(bytes) {
              pendingBytes = swallow.has(name)
                ? null
                : bytes instanceof Uint8Array ? bytes.slice() : new Uint8Array(bytes);
            },
            async close() {
              entry.bytes = pendingBytes;
            },
            async abort() {
              pendingBytes = null;
            },
          };
        },
      };
    },
    async removeEntry(name) {
      files.delete(name);
    },
  };
}

test('names the direct output folder as a safe sibling of the source folder', () => {
  assert.equal(siblingOutputFolderName('Документы'), 'Документы_доб');
  assert.equal(siblingOutputFolderName('Client: Contracts.'), 'Client_ Contracts_доб');
});

test('reserves case-insensitive unique paths for direct folder output', () => {
  const paths = new Set();
  assert.equal(reserveUniqueFilePath(paths, 'Reports/Letter.DOCX', 'DOCX'), 'Reports/Letter.DOCX');
  assert.equal(reserveUniqueFilePath(paths, 'reports/letter.docx', 'DOCX'), 'reports/letter (DOCX).docx');
  assert.equal(reserveUniqueFilePath(paths, 'reports/letter.docx', 'DOCX'), 'reports/letter (DOCX 2).docx');
});

test('writes output bytes into a nested directory without creating an archive', async () => {
  const root = fakeDirectory();
  const bytes = new Uint8Array([0, 7, 128, 255]);
  await writeFileToDirectory(root, 'Contracts/2026/signed.docx', bytes);
  assert.deepEqual(root.directories.get('Contracts').directories.get('2026').files.get('signed.docx').bytes, bytes);
});

test('rejects absolute or parent-traversal paths when saving directly', async () => {
  const root = fakeDirectory();
  await assert.rejects(writeFileToDirectory(root, '../outside.docx', new Uint8Array()), /результата/i);
  await assert.rejects(writeFileToDirectory(root, 'C:\\outside.docx', new Uint8Array()), /результата/i);
  assert.equal(root.directories.size, 0);
});

test('recognises the browser “state changed on disk” failure as retryable', () => {
  assert.equal(isTransientSaveError(stateChangedError()), true);
  assert.equal(isTransientSaveError(new Error('обычная ошибка')), false);
  const busy = describeSaveError(stateChangedError(), SAVE_STAGE.close);
  assert.match(busy, /InvalidStateError, шаг «завершение записи»/);
  assert.match(busy, /файл занят.*антивирус.*облак/);
  assert.doesNotMatch(busy, /длинный путь/, 'длинный путь отвергается раньше, при создании файлов');
  assert.doesNotMatch(busy, /state cached/, 'обманчивый текст браузера не показываем');
  const longPath = describeSaveError(Object.assign(new Error('not found'), { name: 'NotFoundError' }), SAVE_STAGE.swap);
  assert.match(longPath, /NotFoundError, шаг «создание временного файла»/);
  assert.match(longPath, /не приняла временный файл браузера.*длинном пути/);
  assert.match(describeSaveError(stateChangedError(), SAVE_STAGE.create), /слишком длинный путь/);
  const locked = describeSaveError(Object.assign(new Error('locked'), { name: 'NoModificationAllowedError' }), SAVE_STAGE.swap);
  assert.match(locked, /файл занят/);
  assert.match(describeSaveError(Object.assign(new Error('denied'), { name: 'NotAllowedError' })), /разрешения на запись/);
});

test('retries a direct save when the file state changes on disk', async () => {
  const root = fakeDirectory();
  const bytes = new Uint8Array([10, 20, 30]);
  root.failures.set('report.pdf', 1);
  await writeFileToDirectory(root, 'report.pdf', bytes, { attempts: 3, retryDelayMs: 1 });
  assert.deepEqual(root.files.get('report.pdf').bytes, bytes);
});

test('removes the empty placeholder and explains the failure when saves keep failing', async () => {
  const root = fakeDirectory();
  root.failures.set('slides.pdf', 99);
  await assert.rejects(
    writeFileToDirectory(root, 'slides.pdf', new Uint8Array([1, 2, 3]), { attempts: 2, retryDelayMs: 1 }),
    /не смог записать файл в папку.*InvalidStateError/i,
  );
  assert.equal(root.files.has('slides.pdf'), false, 'пустой файл-заглушка должен быть удалён');
});

test('keeps an existing non-empty file when a repeated save fails', async () => {
  const root = fakeDirectory();
  const original = new Uint8Array([5, 6, 7, 8]);
  await writeFileToDirectory(root, 'letter.pdf', original, { attempts: 1 });
  root.failures.set('letter.pdf', 99);
  await assert.rejects(
    writeFileToDirectory(root, 'letter.pdf', new Uint8Array([9]), { attempts: 2, retryDelayMs: 1 }),
    /InvalidStateError/i,
  );
  assert.deepEqual(root.files.get('letter.pdf').bytes, original, 'прежнее содержимое файла не должно пострадать');
});

test('reports an unfinished write when the saved size does not match', async () => {
  const root = fakeDirectory();
  root.swallow.add('broken.pdf');
  await assert.rejects(
    writeFileToDirectory(root, 'broken.pdf', new Uint8Array([1, 2, 3, 4, 5]), { attempts: 2, retryDelayMs: 1 }),
    /записан не полностью/i,
  );
  assert.equal(root.files.has('broken.pdf'), false, 'пустой результат не должен остаться на диске');
});

test('retries when the folder or file handle itself cannot be opened yet', async () => {
  const root = fakeDirectory();
  const bytes = new Uint8Array([1, 2, 3]);
  const failOnce = (target, method) => {
    const original = target[method].bind(target);
    let failed = false;
    target[method] = async (...args) => {
      if (!failed) {
        failed = true;
        throw stateChangedError();
      }
      return original(...args);
    };
  };

  failOnce(root, 'getDirectoryHandle');
  await writeFileToDirectory(root, 'Архив/акт.docx', bytes, { attempts: 2, retryDelayMs: 1 });
  const archive = root.directories.get('Архив');
  assert.deepEqual(archive.files.get('акт.docx').bytes, bytes);

  failOnce(archive, 'getFileHandle');
  await writeFileToDirectory(root, 'Архив/акт.pdf', bytes, { attempts: 2, retryDelayMs: 1 });
  assert.deepEqual(archive.files.get('акт.pdf').bytes, bytes);
});

test('explains the failure when the result folder stays unavailable', async () => {
  const root = fakeDirectory();
  root.getDirectoryHandle = async () => { throw stateChangedError(); };
  await assert.rejects(
    writeFileToDirectory(root, 'Архив/акт.docx', new Uint8Array([1]), { attempts: 2, retryDelayMs: 1 }),
    /шаг «открытие папки».*папка недоступна/i,
  );
});

test('reports the failing step and keeps the placeholder between attempts', async () => {
  const root = fakeDirectory();
  let removals = 0;
  const removeEntry = root.removeEntry.bind(root);
  root.removeEntry = async (name) => { removals += 1; return removeEntry(name); };
  root.failures.set('акт.pdf', 99);
  await assert.rejects(
    writeFileToDirectory(root, 'акт.pdf', new Uint8Array([1]), { attempts: 3, retryDelayMs: 1 }),
    /шаг «создание временного файла»/,
  );
  assert.equal(removals, 1, 'заготовка удаляется один раз — после последней попытки');
});

test('saves through a short name when the browser temp file next to the target is refused', async () => {
  const root = fakeDirectory({ movable: true });
  const folder = await root.getDirectoryHandle('01-01', { create: true });
  folder.failures.set('акт.pdf', 99);
  const bytes = new Uint8Array([1, 2, 3]);
  const started = Date.now();
  await writeFileToDirectory(root, '01-01/акт.pdf', bytes, { attempts: 4, retryDelayMs: 1000 });

  assert.deepEqual(folder.files.get('акт.pdf').bytes, bytes);
  assert.equal(folder.failures.get('акт.pdf'), 98, 'бесполезные повторы прямой записи не нужны');
  assert.equal(root.files.size, 0, 'временный файл не остаётся в папке результата');
  assert.ok(Date.now() - started < 500, 'обход включается без паузы');
});

test('cleans up and names the step when the short-name route fails too', async () => {
  const root = fakeDirectory({ movable: true, moveError: stateChangedError() });
  root.failures.set('акт.pdf', 99);
  await assert.rejects(
    writeFileToDirectory(root, 'акт.pdf', new Uint8Array([1]), { attempts: 3, retryDelayMs: 1 }),
    /InvalidStateError, шаг «перенос на место».*файл занят/,
  );
  assert.equal(root.files.size, 0, 'ни заготовки, ни временного файла');
});
