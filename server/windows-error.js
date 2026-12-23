import { execFile } from 'node:child_process';
import { withLocalCopy } from './write-methods.js';

/**
 * Повторяет отказавшее действие и печатает две строки: сведения о диске «DRIVE|тип|система|свободно»
 * и итог — «OK» либо «HRESULT|текст ошибки в base64». Записанный файл удаляется: это только проверка.
 * Пути передаются переменными окружения: в текст команды они не подставляются.
 */
export const PROBE_SCRIPT = `
$ErrorActionPreference = 'Stop'
$target = $env:SIGN_PROBE_PATH
try {
  $drive = New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($target))
  'DRIVE|{0}|{1}|{2}' -f $drive.DriveType, $drive.DriveFormat, $drive.AvailableFreeSpace
} catch {
  'DRIVE|||'
}
try {
  if ($env:SIGN_PROBE_SOURCE) {
    $bytes = [IO.File]::ReadAllBytes($env:SIGN_PROBE_SOURCE)
    $chunk = 524288
    $stream = [IO.File]::Open($target, 'Create', 'Write', 'None')
    try {
      for ($offset = 0; $offset -lt $bytes.Length; $offset += $chunk) {
        $stream.Write($bytes, $offset, [Math]::Min($chunk, $bytes.Length - $offset))
      }
    } finally { $stream.Dispose() }
    [IO.File]::Delete($target)
  } else {
    [void][IO.Directory]::CreateDirectory($target)
  }
  'OK'
} catch {
  $cause = $_.Exception.GetBaseException()
  '{0}|{1}' -f $cause.HResult, [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($cause.Message))
}
`;

const DRIVE_TYPES = {
  Fixed: 'диск этого компьютера',
  Network: 'сетевой диск',
  Removable: 'съёмный диск',
  Ram: 'диск в памяти',
  CDRom: 'оптический диск',
};

export function parseProbeOutput(output) {
  const lines = String(output ?? '').split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  const [, type = '', format = '', free = ''] = (lines.find((line) => line.startsWith('DRIVE|')) ?? '').split('|');
  const drive = [
    DRIVE_TYPES[type],
    format,
    /^\d+$/.test(free) ? `свободно ${(Number(free) / 1024 ** 3).toFixed(1).replace('.', ',')} ГБ` : '',
  ].filter(Boolean).join(', ');
  const outcome = lines.at(-1);
  if (outcome === 'OK') return { ok: true, drive };
  const match = outcome?.match(/^(-?\d+)\|([A-Za-z0-9+/=]*)$/);
  if (!match) return null;
  const hresult = Number(match[1]) >>> 0;
  return {
    ok: false,
    drive,
    // 0x8007xxxx — обычный код ошибки Windows; прочие значения показываем целиком.
    code: hresult >>> 16 === 0x8007 ? String(hresult & 0xffff) : `0x${hresult.toString(16).toUpperCase()}`,
    message: Buffer.from(match[2], 'base64').toString('utf8').replace(/\s+/g, ' ').trim(),
  };
}

function runPowerShell(target, source) {
  return new Promise((resolve) => {
    execFile('powershell.exe', [
      '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(PROBE_SCRIPT, 'utf16le').toString('base64'),
    ], {
      env: { ...process.env, SIGN_PROBE_PATH: target, SIGN_PROBE_SOURCE: source },
      timeout: 30_000,
      windowsHide: true,
    }, (error, stdout) => resolve(error ? '' : stdout));
  });
}

/**
 * Node.js называет UNKNOWN любую ошибку Windows, для которой у него нет имени, и сам код теряет.
 * ENOENT и EIO тоже неоднозначны: их дают и обрыв связи, и защита папок.
 * Проверка идёт на том же содержимом: маленький файл диск может принять, а настоящий — нет.
 * Возвращает пояснение с настоящим кодом или '' — если узнать его не удалось.
 */
export async function explainUnknownError(error, target, bytes, { platform = process.platform, run = runPowerShell } = {}) {
  if (!['UNKNOWN', 'ENOENT', 'EIO'].includes(error?.code) || platform !== 'win32') return '';
  // Такие пути Windows PowerShell не открывает и вернул бы свою ошибку вместо настоящей.
  if (target.length >= 248) return `Длина пути — ${target.length} символов; возможно, папка не поддерживает такие длинные пути. Путь: ${target}.`;
  const output = error.syscall === 'mkdir'
    ? await run(target, '')
    : await withLocalCopy(bytes, (local) => run(target, local)).catch(() => '');
  const probe = parseProbeOutput(output);
  if (!probe) return `Путь: ${target}.`;
  const place = `Путь: ${target}${probe.drive ? ` (${probe.drive})` : ''}.`;
  if (probe.ok) return `Сразу после отказа Windows то же самое в это место записала: отказ временный либо защита блокирует именно это приложение. ${place}`;
  return `Ответ Windows: ошибка ${probe.code} — ${probe.message} ${place}`;
}
