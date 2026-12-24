import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { findUnreadableOutside } from '../server/outside-read.js';

const base64 = (value) => Buffer.from(value).toString('base64');
const files = ['цел', 'шифр', 'занят'].map((name) => ({ target: `D:\\Р\\${name}.pdf`, hash: 'aa11' }));

test('reports files that another Windows program sees differently', async () => {
  let list = '';
  const run = async (script, env) => {
    list = await readFile(env.SIGN_READ_LIST, 'utf8');
    return [
      `0|aa11|${base64('%PDF-1.7')}|Archive`,
      `1|bb22|${base64(Buffer.from([1, 2, 3, 4, 5, 6, 7, 8]))}|Archive, Encrypted`,
      `2|!${0x80070020 - 2 ** 32}|${base64('Файл занят.')}`,
    ].join('\r\n');
  };
  const problems = await findUnreadableOutside(files, { platform: 'win32', run });
  assert.equal(list, files.map((file) => file.target).join('\r\n'));
  assert.deepEqual([...problems.keys()], [files[1].target, files[2].target]);
  assert.match(problems.get(files[1].target), /начало: 0102030405060708\); атрибуты: Archive, Encrypted/);
  assert.match(problems.get(files[2].target), /ошибка Windows 32 — Файл занят\./);
});

test('does not claim success when the outside check did not run', async () => {
  assert.equal(await findUnreadableOutside(files, { platform: 'win32', run: async () => '' }), null);
  assert.equal(await findUnreadableOutside(files, { platform: 'win32', run: async () => `0|aa11|${base64('%PDF')}|Archive` }), null, 'ответ оборван');
  assert.equal(await findUnreadableOutside(files, { platform: 'linux', run: () => assert.fail('не Windows') }), null);
});

test('warns about paths that usual programs cannot open', async () => {
  const target = `D:\\${'а'.repeat(300)}.pdf`;
  const problems = await findUnreadableOutside([{ target, hash: 'aa11' }], { platform: 'win32', run: () => assert.fail('не нужно') });
  assert.match(problems.get(target), /слишком длинный путь \(307 символов\)/);
});
