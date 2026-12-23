import { execFile } from 'node:child_process';

/**
 * Повторяет отказавшее действие пробным файлом и печатает «HRESULT|текст ошибки в base64» или «OK».
 * Путь передаётся переменной окружения: в текст команды он не подставляется.
 */
export const PROBE_SCRIPT = `
$ErrorActionPreference = 'Stop'
$target = $env:SIGN_PROBE_PATH
try {
  if ($env:SIGN_PROBE_KIND -eq 'mkdir') {
    [void][IO.Directory]::CreateDirectory($target)
  } else {
    $bytes = [Text.Encoding]::ASCII.GetBytes('%PDF-1.4')
    $stream = [IO.File]::Open($target, 'Create', 'Write', 'None')
    try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
    [IO.File]::Delete($target)
  }
  'OK'
} catch {
  $cause = $_.Exception.GetBaseException()
  '{0}|{1}' -f $cause.HResult, [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($cause.Message))
}
`;

export function parseProbeOutput(output) {
  const text = String(output ?? '').trim();
  if (text === 'OK') return { ok: true };
  const match = text.match(/^(-?\d+)\|([A-Za-z0-9+/=]*)$/);
  if (!match) return null;
  const hresult = Number(match[1]) >>> 0;
  return {
    ok: false,
    // 0x8007xxxx — обычный код ошибки Windows; прочие значения показываем целиком.
    code: hresult >>> 16 === 0x8007 ? String(hresult & 0xffff) : `0x${hresult.toString(16).toUpperCase()}`,
    message: Buffer.from(match[2], 'base64').toString('utf8').replace(/\s+/g, ' ').trim(),
  };
}

function runPowerShell(target, kind) {
  return new Promise((resolve) => {
    execFile('powershell.exe', [
      '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(PROBE_SCRIPT, 'utf16le').toString('base64'),
    ], {
      env: { ...process.env, SIGN_PROBE_PATH: target, SIGN_PROBE_KIND: kind },
      timeout: 20_000,
      windowsHide: true,
    }, (error, stdout) => resolve(error ? '' : stdout));
  });
}

/**
 * Node.js называет UNKNOWN любую ошибку Windows, для которой у него нет имени, и сам код теряет.
 * ENOENT тоже неоднозначен: его дают и обрыв связи, и защита папок.
 * Возвращает пояснение с настоящим кодом или '' — если узнать его не удалось.
 */
export async function explainUnknownError(error, target, { platform = process.platform, run = runPowerShell } = {}) {
  if (!['UNKNOWN', 'ENOENT'].includes(error?.code) || platform !== 'win32') return '';
  // Такие пути Windows PowerShell не открывает и вернул бы свою ошибку вместо настоящей.
  if (target.length >= 248) return `Длина пути — ${target.length} символов; возможно, папка не поддерживает такие длинные пути.`;
  const probe = parseProbeOutput(await run(target, error.syscall === 'mkdir' ? 'mkdir' : 'file'));
  if (!probe) return '';
  if (probe.ok) return 'Пробный файл Windows в это же место записала: отказ временный либо защита блокирует именно это приложение или содержимое файла.';
  return `Ответ Windows: ошибка ${probe.code} — ${probe.message}`;
}
