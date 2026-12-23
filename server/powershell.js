import { execFile } from 'node:child_process';

/** Запускает скрипт Windows PowerShell. Данные передаются через env, а не в тексте команды. Сбой — ''. */
export function runPowerShell(script, env, { timeout = 30_000 } = {}) {
  return new Promise((resolve) => {
    execFile('powershell.exe', [
      '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64'),
    ], {
      env: { ...process.env, ...env },
      timeout,
      maxBuffer: 64 * 1024 * 1024,
      windowsHide: true,
    }, (error, stdout) => resolve(error ? '' : stdout));
  });
}

/** Ошибка .NET: код Windows (0x8007xxxx) или HRESULT целиком и текст из base64. */
export function parseWindowsError(hresultText, messageBase64) {
  const hresult = Number(hresultText) >>> 0;
  return {
    code: hresult >>> 16 === 0x8007 ? String(hresult & 0xffff) : `0x${hresult.toString(16).toUpperCase()}`,
    message: Buffer.from(messageBase64, 'base64').toString('utf8').replace(/\s+/g, ' ').trim(),
  };
}
