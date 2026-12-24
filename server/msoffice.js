import { spawn } from 'node:child_process';
import { writeFile } from 'node:fs/promises';
import path from 'node:path';
import { parseWindowsError } from './powershell.js';
import { runProcess } from './run-process.js';

/**
 * Преобразует файлы из списка «id|word или powerpoint|исходный путь|путь PDF» установленным Microsoft Office.
 * Печатает: PID|номер процесса Office, START|id, OK|id, ERR|id|HRESULT|текст ошибки в base64.
 *
 * Макросы отключены (3 — msoAutomationSecurityForceDisable): при автоматизации Office их разрешает.
 * Word запускается отдельным экземпляром, а PowerPoint в системе один, поэтому он закрывается, только
 * если запущен этим скриптом и пользователь ничего в нём не открыл.
 */
export const OFFICE_SCRIPT = `
$ErrorActionPreference = 'Stop'
$script:apps = @{}
$script:owned = @{}
$script:security = @{}
$progIds = @{ word = 'Word.Application'; powerpoint = 'PowerPoint.Application' }
$images = @{ word = 'WINWORD'; powerpoint = 'POWERPNT' }

function Say($text) {
  [Console]::Out.WriteLine($text)
  [Console]::Out.Flush()
}

function Start-App($kind) {
  $image = $images[$kind]
  $before = @(Get-Process -Name $image -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
  $app = New-Object -ComObject $progIds[$kind]
  $script:apps[$kind] = $app
  $script:owned[$kind] = ($kind -eq 'word') -or ($before.Count -eq 0)
  if ($script:owned[$kind]) {
    $fresh = @(Get-CimInstance Win32_Process -Filter "Name='$image.EXE'" -ErrorAction SilentlyContinue |
      Where-Object { ($before -notcontains $_.ProcessId) -and ($_.CommandLine -match 'automation|embedding') })
    foreach ($process in $fresh) { Say ('PID|{0}' -f $process.ProcessId) }
  }
}

function Convert-One($kind, $source, $target) {
  $app = $script:apps[$kind]
  $document = $null
  # Перед каждым файлом: если настройка сорвалась в прошлый раз, макросы всё равно не запустятся.
  if ($null -eq $script:security[$kind]) { $script:security[$kind] = $app.AutomationSecurity }
  $app.AutomationSecurity = 3
  if ($kind -eq 'word') {
    $app.Visible = $false
    $app.DisplayAlerts = 0
  } elseif ($script:owned[$kind]) {
    $app.DisplayAlerts = 1
  }
  try {
    if ($kind -eq 'word') {
      $document = $app.Documents.Open($source, $false, $true, $false, 'no-password')
      $document.ExportAsFixedFormat($target, 17)
    } else {
      $document = $app.Presentations.Open($source, -1, 0, 0)
      $document.SaveAs($target, 32)
    }
  } finally {
    if ($document) {
      try {
        if ($kind -eq 'word') { $document.Close($false) } else { $document.Close() }
      } catch { }
      [void][Runtime.InteropServices.Marshal]::ReleaseComObject($document)
    }
  }
}

function Test-App($kind) {
  if (-not $script:apps[$kind]) { return $false }
  try {
    [void]$script:apps[$kind].Name
    return $true
  } catch {
    $script:apps[$kind] = $null
    return $false
  }
}

try {
  foreach ($line in [IO.File]::ReadAllLines($env:SIGN_OFFICE_JOBS, [Text.Encoding]::UTF8)) {
    $id, $kind, $source, $target = $line.Split('|')
    Say ('START|{0}' -f $id)
    for ($attempt = 1; $attempt -le 5; $attempt++) {
      try {
        if (-not (Test-App $kind)) { Start-App $kind }
        Convert-One $kind $source $target
        Say ('OK|{0}' -f $id)
        break
      } catch {
        $cause = $_.Exception.GetBaseException()
        if (($cause.HResult -eq -2147418111) -and ($attempt -lt 5)) {
          Start-Sleep -Seconds 2
          continue
        }
        Say ('ERR|{0}|{1}|{2}' -f $id, $cause.HResult, [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($cause.Message)))
        break
      }
    }
  }
} finally {
  foreach ($kind in @('word', 'powerpoint')) {
    if (-not (Test-App $kind)) { continue }
    $app = $script:apps[$kind]
    try {
      if ($null -ne $script:security[$kind]) { $app.AutomationSecurity = $script:security[$kind] }
      if ($script:owned[$kind] -and (($kind -eq 'word') -or ($app.Presentations.Count -eq 0))) { $app.Quit() }
    } catch { }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

const PROGRAMS = { word: 'Word', powerpoint: 'PowerPoint' };
const kindOf = (file) => (file.extension === '.docx' ? 'word' : 'powerpoint');

/** Разбирает построчный вывод скрипта по мере поступления. */
export function createOfficeOutputParser() {
  let rest = '';
  const state = { pids: [], failed: new Map(), steps: 0 };
  return {
    state,
    push(text) {
      const lines = (rest + text).split(/\r?\n/);
      rest = lines.pop();
      for (const line of lines) {
        const [type, value, hresult, message = ''] = line.trim().split('|');
        if (type === 'PID' && /^\d+$/.test(value)) state.pids.push(value);
        if (['START', 'OK', 'ERR'].includes(type)) state.steps += 1;
        if (type === 'ERR') state.failed.set(value, parseWindowsError(hresult, message));
      }
    },
  };
}

function explainOfficeError(program, { code, message }) {
  if (code === '0x80040154') return `${program} не установлен на этом компьютере. Выберите конвертер LibreOffice.`;
  return `${program} не создал PDF: ${message || 'неизвестная ошибка'} (код ${code})`;
}

function killProcesses(pids) {
  for (const pid of pids) {
    spawn('taskkill', ['/PID', pid, '/T', '/F'], { windowsHide: true, stdio: 'ignore' }).on('error', () => {});
  }
}

async function isRegistered(progId) {
  try {
    await runProcess('reg.exe', ['query', `HKCR\\${progId}\\CLSID`, '/ve'], 5000);
    return true;
  } catch {
    return false;
  }
}

export function createMsOfficeEngine({ platform = process.platform, registered = isRegistered, run = runProcess, kill = killProcesses } = {}) {
  let detection = null;
  let queue = Promise.resolve();

  const convert = async (files, { directory, signal }) => {
    if (signal?.aborted) return { error: signal.reason };
    const list = path.join(directory, 'office-jobs.txt');
    await writeFile(list, files.map((file) => [file.id, kindOf(file), file.input, file.output].join('|')).join('\r\n'), 'utf8');
    const parser = createOfficeOutputParser();
    let error = null;
    try {
      await run('powershell.exe', [
        '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(OFFICE_SCRIPT, 'utf16le').toString('base64'),
      ], () => Math.max(...files.map((file) => file.limitMs)), {
        signal,
        env: { SIGN_OFFICE_JOBS: list },
        onStdout: parser.push,
        progress: () => parser.state.steps,
        // Word и PowerPoint — не дочерние процессы скрипта: завершаем только те, что он сам запустил.
        onKill: () => kill(parser.state.pids),
      });
    } catch (runError) {
      error = runError;
    }
    const failed = new Map(files.filter((file) => parser.state.failed.has(file.id))
      .map((file) => [file.id, explainOfficeError(PROGRAMS[kindOf(file)], parser.state.failed.get(file.id))]));
    return { failed, error };
  };

  return {
    name: 'Microsoft Office',
    async detect(refresh = false) {
      if (platform !== 'win32') return { word: false, powerPoint: false, hint: 'Microsoft Office доступен только в Windows.' };
      if (refresh || !detection) detection = Promise.all([registered('Word.Application'), registered('PowerPoint.Application')]);
      const [word, powerPoint] = await detection;
      const missing = [!word && 'Word', !powerPoint && 'PowerPoint'].filter(Boolean);
      return { word, powerPoint, hint: missing.length ? `На этом компьютере не найден Microsoft ${missing.join(' и ')}. Нужна установленная программа, а не веб-версия.` : null };
    },
    /** Запуски идут по одному: PowerPoint в системе один, и соседний запуск закрыл бы его. */
    run(files, options) {
      const result = queue.then(() => convert(files, options));
      queue = result.catch(() => {});
      return result;
    },
  };
}
