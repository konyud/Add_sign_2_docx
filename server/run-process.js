import { spawn } from 'node:child_process';

const isWindows = process.platform === 'win32';
const CHECK_INTERVAL_MS = 500;
const KILL_GRACE_MS = 5000;

/**
 * Завершает процесс со всеми дочерними. В Windows soffice.com и soffice.exe — только обёртки:
 * без /T настоящий soffice.bin продолжал бы работать и занимать процессор.
 */
function killTree(child) {
  if (isWindows && child.pid) {
    const killer = spawn('taskkill', ['/PID', String(child.pid), '/T', '/F'], { windowsHide: true, stdio: 'ignore' });
    killer.on('error', () => child.kill('SIGKILL'));
    return;
  }
  child.kill('SIGKILL');
}

/**
 * Запускает программу и ждёт её завершения. Время отсчитывается заново, когда меняется progress():
 * так ограничивается каждый файл пакета, а не пакет целиком. limitMs — число или функция.
 */
export function runProcess(command, args, limitMs = 10000, {
  signal, env, onStdout, onKill, progress, timeoutMessage = 'Превышено время ожидания.', checkIntervalMs = CHECK_INTERVAL_MS,
} = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, args, {
      windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'], ...(env && { env: { ...process.env, ...env } }),
    });
    let settled = false;
    let stdout = '';
    let stderr = '';
    let terminationError = null;
    let graceTimer = null;
    let lastProgress = progress?.();
    let startedAt = Date.now();

    const finish = (error, result) => {
      if (settled) return;
      settled = true;
      clearInterval(timer);
      clearTimeout(graceTimer);
      signal?.removeEventListener('abort', onAbort);
      if (error) reject(error);
      else resolve(result);
    };
    const terminate = (error) => {
      if (settled || terminationError) return;
      terminationError = error;
      try {
        killTree(child);
        onKill?.();
      } catch {
        // Процесс мог уже завершиться сам.
      }
      graceTimer = setTimeout(() => finish(terminationError), KILL_GRACE_MS);
    };
    const onAbort = () => terminate(signal?.reason instanceof Error
      ? signal.reason
      : Object.assign(new Error('Операция отменена.'), { name: 'AbortError' }));
    const timer = setInterval(() => {
      const current = progress?.();
      if (current !== lastProgress) {
        lastProgress = current;
        startedAt = Date.now();
      }
      const limit = typeof limitMs === 'function' ? limitMs() : limitMs;
      if (Date.now() - startedAt >= limit) terminate(Object.assign(new Error(timeoutMessage), { code: 'TIMEOUT' }));
    }, Math.min(checkIntervalMs, typeof limitMs === 'number' ? limitMs : checkIntervalMs));

    child.stdout.on('data', (chunk) => {
      stdout += chunk.toString();
      onStdout?.(chunk.toString());
    });
    child.stderr.on('data', (chunk) => { stderr += chunk.toString(); });
    child.on('error', (error) => finish(error));
    child.on('close', (code) => {
      if (terminationError) finish(terminationError);
      else if (code === 0) finish(null, { stdout, stderr });
      else finish(new Error((stderr || stdout || `Код завершения ${code}`).trim().slice(-1200)));
    });
    if (signal?.aborted) onAbort();
    else signal?.addEventListener('abort', onAbort, { once: true });
  });
}
