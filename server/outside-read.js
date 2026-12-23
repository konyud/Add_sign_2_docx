import { parseWindowsError, runPowerShell } from './powershell.js';
import { withLocalCopy } from './write-methods.js';

/** Обычные программы Windows не открывают файлы, полный путь к которым длиннее. */
export const MAX_USUAL_PATH = 259;

/**
 * Открывает файлы из списка так, как это делают обычные программы, и печатает для каждого
 * «номер|sha256|первые байты в base64|атрибуты» или «номер|!HRESULT|текст ошибки в base64».
 */
export const READ_SCRIPT = `
$ErrorActionPreference = 'Stop'
$hasher = New-Object Security.Cryptography.SHA256CryptoServiceProvider
$index = 0
foreach ($path in [IO.File]::ReadAllLines($env:SIGN_READ_LIST, [Text.Encoding]::UTF8)) {
  try {
    $stream = [IO.File]::Open($path, 'Open', 'Read', 'Read')
    try {
      $head = New-Object byte[] 8
      [void]$stream.Read($head, 0, 8)
      $stream.Position = 0
      $hash = [BitConverter]::ToString($hasher.ComputeHash($stream)).Replace('-', '').ToLower()
    } finally { $stream.Dispose() }
    '{0}|{1}|{2}|{3}' -f $index, $hash, [Convert]::ToBase64String($head), [IO.File]::GetAttributes($path)
  } catch {
    $cause = $_.Exception.GetBaseException()
    '{0}|!{1}|{2}' -f $index, $cause.HResult, [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($cause.Message))
  }
  $index++
}
`;

function describeProblem(line, expected) {
  const [, hash, payload = '', attributes = ''] = line.split('|');
  if (hash.startsWith('!')) {
    const { code, message } = parseWindowsError(hash.slice(1), payload);
    return `другая программа не может его открыть: ошибка Windows ${code} — ${message}`;
  }
  if (hash === expected) return '';
  const head = Buffer.from(payload, 'base64');
  const start = head.toString('latin1').startsWith('%PDF-')
    ? 'начало верное, дальше данные отличаются'
    : `вместо документа другие данные (начало: ${head.toString('hex')})`;
  return `другая программа видит в нём не то, что приложение: ${start}; атрибуты: ${attributes || 'нет'}. Так бывает, когда файлы шифрует система защиты компьютера`;
}

/**
 * Проверяет файлы [{ target, hash }] отдельным процессом Windows. Своей проверки мало: защита и
 * шифрование могут показывать приложению целый файл, а программе просмотра — нечитаемый.
 * Возвращает Map(target → проблема) или null, если проверить не удалось.
 */
export async function findUnreadableOutside(files, { platform = process.platform, run = runPowerShell } = {}) {
  if (platform !== 'win32') return null;
  const problems = new Map();
  const usual = [];
  for (const file of files) {
    if (file.target.length > MAX_USUAL_PATH) {
      problems.set(file.target, `слишком длинный путь (${file.target.length} символов): обычные программы открывают не длиннее ${MAX_USUAL_PATH}. Выберите папку с коротким путём, например D:\\Результат`);
    } else usual.push(file);
  }
  if (!usual.length) return problems;
  const list = Buffer.from(usual.map((file) => file.target).join('\r\n'), 'utf8');
  const output = await withLocalCopy(list, (local) => run(READ_SCRIPT, { SIGN_READ_LIST: local }, { timeout: 60_000 + usual.length * 2000 })).catch(() => '');
  const lines = new Map(String(output).split(/\r?\n/).filter((line) => /^\d+\|/.test(line)).map((line) => [Number(line.split('|')[0]), line]));
  if (usual.some((_, index) => !lines.has(index))) return problems.size ? problems : null;
  usual.forEach((file, index) => {
    const problem = describeProblem(lines.get(index), file.hash);
    if (problem) problems.set(file.target, problem);
  });
  return problems;
}
