import { spawn } from 'node:child_process';
import JSZip from 'jszip';
import { mkdir, mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { LIBREOFFICE_PDF_EXTENSIONS, PRESENTATION_EXTENSIONS, WORD_DOCX_CONVERSION_EXTENSIONS } from './src/formats.js';
import {
  MAX_PDF_BATCH_FILES,
  OFFICE_CONVERSION_TIMEOUT_MS,
  OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS,
} from './src/pdf-batch.js';
import { resolveDocxConversionEngine, resolvePresentationPdfEngine } from './src/office-engines.js';
import { defineConfig } from 'vite';

const isWindows = process.platform === 'win32';
let officeDiagnosticSequence = 0;

function createOfficeDiagnosticId(prefix = 'server') {
  officeDiagnosticSequence += 1;
  return `${prefix}-${officeDiagnosticSequence}`;
}

function getOfficeDiagnosticId(request) {
  const requestedId = request.headers['x-docx-sign-diagnostic-id'];
  return typeof requestedId === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(requestedId)
    ? requestedId
    : createOfficeDiagnosticId();
}

function logOfficeDiagnostic(diagnosticId, message) {
  console.info(`[Office diagnostic ${diagnosticId}] ${message}`);
}

function elapsedOfficeDiagnosticMs(startedAt) {
  return Math.max(0, Math.round(performance.now() - startedAt));
}

const unpackedResourceRoot = process.env.DOCX_SIGN_UNPACKED_ROOT;
const unblockOfficeFilesScriptPath = unpackedResourceRoot
  ? path.join(unpackedResourceRoot, 'Check-UnblockOfficeFiles.ps1')
  : fileURLToPath(new URL('./Check-UnblockOfficeFiles.ps1', import.meta.url));
const unblockOfficeExtensions = new Set(['.doc', '.docx', '.odt', '.ppt', '.pptx', '.odp']);
const libreOfficeCandidates = [
  process.env.LIBREOFFICE_PATH,
  process.env.SOFFICE_PATH,
  ...(isWindows
    ? [
        'soffice.com',
        'soffice.exe',
        'soffice',
        path.join(process.env.ProgramFiles || 'C:\\Program Files', 'LibreOffice', 'program', 'soffice.com'),
        path.join(process.env.ProgramFiles || 'C:\\Program Files', 'LibreOffice', 'program', 'soffice.exe'),
        path.join(process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)', 'LibreOffice', 'program', 'soffice.com'),
        path.join(process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)', 'LibreOffice', 'program', 'soffice.exe'),
        process.env.LOCALAPPDATA && path.join(process.env.LOCALAPPDATA, 'Programs', 'LibreOffice', 'program', 'soffice.com'),
        process.env.LOCALAPPDATA && path.join(process.env.LOCALAPPDATA, 'Programs', 'LibreOffice', 'program', 'soffice.exe'),
      ]
    : ['libreoffice', 'soffice']),
].filter(Boolean).map((candidate) => String(candidate).trim().replace(/^['"]|['"]$/g, ''));

const wordPdfBatchScript = String.raw`param([string]$InputDirectory, [string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [Console]::OutputEncoding
$batchClock = [System.Diagnostics.Stopwatch]::StartNew()
function Write-OfficeDiagnostic([string]$Message) {
  [Console]::Error.WriteLine("DOCX_SIGN_OFFICE_DIAG $Message")
  [Console]::Error.Flush()
}
$word = $null
$results = @{}
$existingWordPids = @()
$ownedWordPid = 0
try { $existingWordPids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id }) } catch {}
try {
  Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class DocxSignWordNativeMethods
{
  [DllImport("user32.dll", SetLastError = true)]
  public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
  Write-OfficeDiagnostic 'engine=Word stage=launch-start'
  $word = New-Object -ComObject Word.Application
  $showWord = $env:DOCX_SIGN_DIAGNOSTIC_WORD_VISIBLE -eq '1'
  $word.Visible = $showWord
  $word.DisplayAlerts = if ($showWord) { -1 } else { 0 }
  try { $word.AutomationSecurity = 3 } catch {}
  $wordPidValue = [uint32]0
  try { [void][DocxSignWordNativeMethods]::GetWindowThreadProcessId([IntPtr]$word.Hwnd, [ref]$wordPidValue) } catch {}
  if ($wordPidValue -eq 0) {
    try {
      $newWordProcesses = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $existingWordPids -notcontains [int]$_.Id })
      if ($newWordProcesses.Count -eq 1) { $wordPidValue = [uint32]$newWordProcesses[0].Id }
    } catch {}
  }
  if ($wordPidValue -gt 0 -and $existingWordPids -notcontains [int]$wordPidValue) { $ownedWordPid = [int]$wordPidValue }
  Write-OfficeDiagnostic "engine=Word stage=launch-done elapsed_ms=$($batchClock.ElapsedMilliseconds) visible=$showWord display_alerts=$($word.DisplayAlerts) word_pid=$wordPidValue owned_word_pid=$ownedWordPid"
  $enumerationClock = [System.Diagnostics.Stopwatch]::StartNew()
  Write-OfficeDiagnostic 'engine=Word stage=enumerate-start'
  $documents = @(Get-ChildItem -LiteralPath $InputDirectory -Filter '*.docx' -File | Sort-Object Name)
  Write-OfficeDiagnostic "engine=Word stage=enumerate-done elapsed_ms=$($enumerationClock.ElapsedMilliseconds) file_count=$($documents.Count)"
  foreach ($inputFile in $documents) {
    $fileId = $inputFile.BaseName
    $document = $null
    $stageClock = [System.Diagnostics.Stopwatch]::StartNew()
    $outputPath = Join-Path $OutputDirectory ($fileId + '.pdf')
    try {
      Write-OfficeDiagnostic "engine=Word file=$fileId stage=open-start total_ms=$($batchClock.ElapsedMilliseconds)"
      $document = $word.Documents.Open($inputFile.FullName, $false, $true, $false)
      Write-OfficeDiagnostic "engine=Word file=$fileId stage=open-done elapsed_ms=$($stageClock.ElapsedMilliseconds) total_ms=$($batchClock.ElapsedMilliseconds)"
      [void]$stageClock.Restart()
      Write-OfficeDiagnostic "engine=Word file=$fileId stage=export-pdf-start total_ms=$($batchClock.ElapsedMilliseconds)"
      [void]$document.ExportAsFixedFormat($outputPath, 17)
      if (Test-Path -LiteralPath $outputPath -PathType Leaf) {
        $pdfBytes = (Get-Item -LiteralPath $outputPath).Length
        $results[$fileId] = @{ ok = $true }
        Write-OfficeDiagnostic "engine=Word file=$fileId stage=export-pdf-done elapsed_ms=$($stageClock.ElapsedMilliseconds) pdf_bytes=$pdfBytes total_ms=$($batchClock.ElapsedMilliseconds)"
      } else {
        throw 'Microsoft Word did not create a PDF file.'
      }
    } catch {
      $results[$fileId] = @{ ok = $false; error = [string]$_.Exception.Message }
      Write-OfficeDiagnostic "engine=Word file=$fileId stage=file-error elapsed_ms=$($stageClock.ElapsedMilliseconds) total_ms=$($batchClock.ElapsedMilliseconds)"
    } finally {
      if ($null -ne $document) {
        [void]$stageClock.Restart()
        Write-OfficeDiagnostic "engine=Word file=$fileId stage=close-start total_ms=$($batchClock.ElapsedMilliseconds)"
        try { [void]$document.Close(0) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) } catch {}
        Write-OfficeDiagnostic "engine=Word file=$fileId stage=close-done elapsed_ms=$($stageClock.ElapsedMilliseconds) total_ms=$($batchClock.ElapsedMilliseconds)"
      }
    }
  }
  Write-OfficeDiagnostic "engine=Word stage=batch-done elapsed_ms=$($batchClock.ElapsedMilliseconds)"
} catch {
  [Console]::Error.WriteLine([string]$_.Exception.Message)
  Write-OfficeDiagnostic "engine=Word stage=batch-error elapsed_ms=$($batchClock.ElapsedMilliseconds)"
  exit 1
} finally {
  if ($null -ne $word) {
    Write-OfficeDiagnostic "engine=Word stage=quit-start total_ms=$($batchClock.ElapsedMilliseconds)"
    try { [void]$word.Quit(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Write-OfficeDiagnostic "engine=Word stage=quit-done total_ms=$($batchClock.ElapsedMilliseconds)"
  }
}
Write-Output (ConvertTo-Json -InputObject @{ files = $results } -Compress -Depth 5)
`;

const wordPdfVbsBatchScript = String.raw`Option Explicit
On Error Resume Next
Dim fso, shell, env, inputDirectory, outputDirectory, word, document
Dim existingWordPids, currentWordPids, wordPid, ownedWordPid, processKey
Dim showWord, batchStarted, stageStarted, fileId, inputPath, outputPath
Dim resultJson, firstResult, fileIndex, fileCount, pdfBytes, errorCode
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
Set env = shell.Environment("PROCESS")
If CStr(env("DOCX_SIGN_WORD_HOST_SELF_TEST")) = "1" Then
  WScript.StdOut.WriteLine "WORD_VBS_HOST_OK"
  WScript.Quit 0
End If
inputDirectory = WScript.Arguments(0)
outputDirectory = WScript.Arguments(1)
showWord = (CStr(env("DOCX_SIGN_DIAGNOSTIC_WORD_VISIBLE")) = "1")
Set existingWordPids = GetWordPids()
wordPid = 0
ownedWordPid = 0
batchStarted = Timer
Call WriteDiagnostic("engine=Word stage=launch-start")
Set word = CreateObject("Word.Application")
If Err.Number <> 0 Then
  errorCode = Hex(Err.Number)
  Call WriteDiagnostic("engine=Word stage=launch-error hresult=" & errorCode)
  WScript.StdErr.WriteLine "Word COM activation failed: " & errorCode
  WScript.Quit 1
End If
Err.Clear
word.Visible = showWord
If showWord Then
  word.DisplayAlerts = -1
Else
  word.DisplayAlerts = 0
End If
word.AutomationSecurity = 3
Err.Clear
Set currentWordPids = GetWordPids()
For Each processKey In currentWordPids.Keys
  If Not existingWordPids.Exists(CStr(processKey)) Then
    If wordPid = 0 Then
      wordPid = CLng(processKey)
    Else
      wordPid = 0
      Exit For
    End If
  End If
Next
If wordPid > 0 Then ownedWordPid = wordPid
Call WriteDiagnostic("engine=Word stage=launch-done elapsed_ms=" & ElapsedMs(batchStarted) & " visible=" & LCase(CStr(showWord)) & " word_pid=" & wordPid & " owned_word_pid=" & ownedWordPid)
fileCount = 0
For fileIndex = 0 To 9999
  fileId = Right("0000" & CStr(fileIndex), 4)
  inputPath = fso.BuildPath(inputDirectory, fileId & ".docx")
  If fso.FileExists(inputPath) Then fileCount = fileCount + 1
Next
Call WriteDiagnostic("engine=Word stage=enumerate-done elapsed_ms=" & ElapsedMs(batchStarted) & " file_count=" & fileCount)
resultJson = "{""files"":{"
firstResult = True
For fileIndex = 0 To 9999
  fileId = Right("0000" & CStr(fileIndex), 4)
  inputPath = fso.BuildPath(inputDirectory, fileId & ".docx")
  If fso.FileExists(inputPath) Then
    outputPath = fso.BuildPath(outputDirectory, fileId & ".pdf")
    Set document = Nothing
    stageStarted = Timer
    Call WriteDiagnostic("engine=Word file=" & fileId & " stage=open-start total_ms=" & ElapsedMs(batchStarted))
    Set document = word.Documents.Open(inputPath, False, True, False)
    If Err.Number <> 0 Then
      errorCode = Hex(Err.Number)
      Err.Clear
      Call WriteDiagnostic("engine=Word file=" & fileId & " stage=open-error hresult=" & errorCode & " elapsed_ms=" & ElapsedMs(stageStarted))
      If Not firstResult Then resultJson = resultJson & ","
      resultJson = resultJson & Chr(34) & fileId & Chr(34) & ":{""ok"":false}"
      firstResult = False
    Else
      Call WriteDiagnostic("engine=Word file=" & fileId & " stage=open-done elapsed_ms=" & ElapsedMs(stageStarted) & " total_ms=" & ElapsedMs(batchStarted))
      stageStarted = Timer
      Call WriteDiagnostic("engine=Word file=" & fileId & " stage=export-pdf-start total_ms=" & ElapsedMs(batchStarted))
      document.ExportAsFixedFormat outputPath, 17
      If Err.Number <> 0 Then
        errorCode = Hex(Err.Number)
        Err.Clear
        Call WriteDiagnostic("engine=Word file=" & fileId & " stage=export-pdf-error hresult=" & errorCode & " elapsed_ms=" & ElapsedMs(stageStarted))
      End If
      If fso.FileExists(outputPath) Then
        pdfBytes = fso.GetFile(outputPath).Size
        If pdfBytes >= 100 Then
          Call WriteDiagnostic("engine=Word file=" & fileId & " stage=export-pdf-done elapsed_ms=" & ElapsedMs(stageStarted) & " pdf_bytes=" & pdfBytes & " total_ms=" & ElapsedMs(batchStarted))
          If Not firstResult Then resultJson = resultJson & ","
          resultJson = resultJson & Chr(34) & fileId & Chr(34) & ":{""ok"":true}"
          firstResult = False
        Else
          Call WriteDiagnostic("engine=Word file=" & fileId & " stage=export-pdf-invalid pdf_bytes=" & pdfBytes)
          If Not firstResult Then resultJson = resultJson & ","
          resultJson = resultJson & Chr(34) & fileId & Chr(34) & ":{""ok"":false}"
          firstResult = False
        End If
      Else
        If Err.Number = 0 Then Call WriteDiagnostic("engine=Word file=" & fileId & " stage=export-pdf-missing elapsed_ms=" & ElapsedMs(stageStarted))
        Err.Clear
        If Not firstResult Then resultJson = resultJson & ","
        resultJson = resultJson & Chr(34) & fileId & Chr(34) & ":{""ok"":false}"
        firstResult = False
      End If
    End If
    If Not document Is Nothing Then
      Call WriteDiagnostic("engine=Word file=" & fileId & " stage=close-start total_ms=" & ElapsedMs(batchStarted))
      document.Close 0
      Err.Clear
      Set document = Nothing
      Call WriteDiagnostic("engine=Word file=" & fileId & " stage=close-done total_ms=" & ElapsedMs(batchStarted))
    End If
  End If
Next
Call WriteDiagnostic("engine=Word stage=batch-done elapsed_ms=" & ElapsedMs(batchStarted))
If Not word Is Nothing Then
  Call WriteDiagnostic("engine=Word stage=quit-start total_ms=" & ElapsedMs(batchStarted))
  word.Quit 0
  Err.Clear
  Set word = Nothing
  Call WriteDiagnostic("engine=Word stage=quit-done total_ms=" & ElapsedMs(batchStarted))
End If
WScript.StdOut.WriteLine resultJson & "}}"
WScript.Quit 0

Sub WriteDiagnostic(message)
  WScript.StdErr.WriteLine "DOCX_SIGN_OFFICE_DIAG " & message
End Sub

Function ElapsedMs(startValue)
  Dim elapsed
  elapsed = Timer - startValue
  If elapsed < 0 Then elapsed = elapsed + 86400
  ElapsedMs = CLng(elapsed * 1000)
End Function

Function GetWordPids()
  Dim pidSet, wmi, processes, process
  Set pidSet = CreateObject("Scripting.Dictionary")
  On Error Resume Next
  Set wmi = GetObject("winmgmts:\\.\root\cimv2")
  Set processes = wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name='WINWORD.EXE'")
  For Each process In processes
    pidSet(CStr(process.ProcessId)) = True
  Next
  Err.Clear
  On Error GoTo 0
  Set GetWordPids = pidSet
End Function
`;

const wordDocxConversionScript = String.raw`param([string]$InputPath, [string]$OutputPath)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [Console]::OutputEncoding
$batchClock = [System.Diagnostics.Stopwatch]::StartNew()
$stageClock = [System.Diagnostics.Stopwatch]::StartNew()
function Write-OfficeDiagnostic([string]$Message) {
  [Console]::Error.WriteLine("DOCX_SIGN_OFFICE_DIAG $Message")
  [Console]::Error.Flush()
}
$word = $null
$document = $null
try {
  Write-OfficeDiagnostic 'engine=Word stage=launch-start'
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  try { $word.AutomationSecurity = 3 } catch {}
  Write-OfficeDiagnostic "engine=Word stage=launch-done elapsed_ms=$($batchClock.ElapsedMilliseconds)"
  Write-OfficeDiagnostic "engine=Word stage=open-start total_ms=$($batchClock.ElapsedMilliseconds)"
  [void]$stageClock.Restart()
  $document = $word.Documents.Open($InputPath, $false, $true, $false)
  Write-OfficeDiagnostic "engine=Word stage=open-done elapsed_ms=$($stageClock.ElapsedMilliseconds) total_ms=$($batchClock.ElapsedMilliseconds)"
  Write-OfficeDiagnostic "engine=Word stage=save-docx-start total_ms=$($batchClock.ElapsedMilliseconds)"
  [void]$stageClock.Restart()
  [void]$document.SaveAs2($OutputPath, 12)
  if (-not (Test-Path -LiteralPath $OutputPath -PathType Leaf)) {
    throw 'Microsoft Word did not create a DOCX file.'
  }
  Write-OfficeDiagnostic "engine=Word stage=save-docx-done elapsed_ms=$($stageClock.ElapsedMilliseconds) output_bytes=$((Get-Item -LiteralPath $OutputPath).Length) total_ms=$($batchClock.ElapsedMilliseconds)"
  Write-Output 'WORD_DOCX_CREATED'
} catch {
  [Console]::Error.WriteLine([string]$_.Exception.Message)
  Write-OfficeDiagnostic "engine=Word stage=conversion-error elapsed_ms=$($batchClock.ElapsedMilliseconds)"
  exit 1
} finally {
  if ($null -ne $document) {
    [void]$stageClock.Restart()
    Write-OfficeDiagnostic "engine=Word stage=close-start total_ms=$($batchClock.ElapsedMilliseconds)"
    try { [void]$document.Close(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) } catch {}
    Write-OfficeDiagnostic "engine=Word stage=close-done elapsed_ms=$($stageClock.ElapsedMilliseconds) total_ms=$($batchClock.ElapsedMilliseconds)"
  }
  if ($null -ne $word) {
    [void]$stageClock.Restart()
    Write-OfficeDiagnostic "engine=Word stage=quit-start total_ms=$($batchClock.ElapsedMilliseconds)"
    try { [void]$word.Quit(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Write-OfficeDiagnostic "engine=Word stage=quit-done elapsed_ms=$($stageClock.ElapsedMilliseconds) total_ms=$($batchClock.ElapsedMilliseconds)"
  }
}`;

const powerPointPdfBatchScript = String.raw`param([string]$InputDirectory, [string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [Console]::OutputEncoding
$powerPoint = $null
$results = @{}
try {
  $powerPoint = New-Object -ComObject PowerPoint.Application
  $powerPoint.Visible = 0
  $powerPoint.DisplayAlerts = 1
  try { $powerPoint.AutomationSecurity = 3 } catch {}
  $presentations = Get-ChildItem -LiteralPath $InputDirectory -File | Sort-Object Name
  foreach ($inputFile in $presentations) {
    $presentation = $null
    $outputPath = Join-Path $OutputDirectory ($inputFile.BaseName + '.pdf')
    try {
      $presentation = $powerPoint.Presentations.Open($inputFile.FullName, -1, 0, 0)
      $presentation.ExportAsFixedFormat($outputPath, 2)
      if (Test-Path -LiteralPath $outputPath) {
        $results[$inputFile.BaseName] = @{ ok = $true }
      } else {
        throw 'Microsoft PowerPoint did not create a PDF file.'
      }
    } catch {
      $results[$inputFile.BaseName] = @{ ok = $false; error = [string]$_.Exception.Message }
    } finally {
      if ($null -ne $presentation) {
        try { [void]$presentation.Close() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($presentation) } catch {}
      }
    }
  }
} catch {
  [Console]::Error.WriteLine([string]$_.Exception.Message)
  exit 1
} finally {
  if ($null -ne $powerPoint) {
    try { [void]$powerPoint.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($powerPoint) } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
  }
}
Write-Output (ConvertTo-Json -InputObject @{ files = $results } -Compress -Depth 5)
`;

function formatTimeoutDuration(timeoutMs) {
  const totalSeconds = Math.max(1, Math.ceil(timeoutMs / 1000));
  if (totalSeconds >= 60) return `${Math.ceil(totalSeconds / 60)} мин.`;
  return `${totalSeconds} сек.`;
}

function createOfficeDiagnosticReporter(engine, diagnosticId = createOfficeDiagnosticId()) {
  let buffered = '';
  let latest = '';
  let ownedWordPid = 0;
  return {
    onStderr(chunk) {
      buffered += chunk.toString();
      const lines = buffered.split(/\r?\n/);
      buffered = lines.pop() || '';
      for (const line of lines) {
        const marker = 'DOCX_SIGN_OFFICE_DIAG ';
        const markerIndex = line.indexOf(marker);
        if (markerIndex < 0) continue;
        latest = line.slice(markerIndex + marker.length).trim();
        const ownedWordPidMatch = latest.match(/\bowned_word_pid=(\d+)\b/);
        if (ownedWordPidMatch) ownedWordPid = Number(ownedWordPidMatch[1]);
        if (latest) logOfficeDiagnostic(diagnosticId, `engine=${engine} ${latest}`);
      }
    },
    latest() {
      return latest;
    },
    ownedWordPid() {
      return ownedWordPid;
    },
  };
}

function terminateOwnedWordProcess(pid, diagnosticId, operationLabel, reason) {
  if (!isWindows || !Number.isSafeInteger(pid) || pid < 1) return;
  const killer = spawn('taskkill.exe', ['/PID', String(pid), '/F'], {
    windowsHide: true,
    stdio: 'ignore',
  });
  killer.on('error', (error) => {
    logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=owned-word-terminate-failed pid=${pid} reason=${reason} error_name=${error.name || 'Error'}`);
  });
  killer.on('close', (code) => {
    logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=owned-word-terminate-done pid=${pid} reason=${reason} exit_code=${code}`);
  });
}

function runProcess(command, args, timeoutMs = 10000, { signal, onStdout, onStderr, onTerminate } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, args, { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let settled = false;
    let stdout = '';
    let stderr = '';
    let terminationError = null;
    const finish = (error, result) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      signal?.removeEventListener('abort', onAbort);
      if (error) reject(error);
      else resolve(result);
    };
    const killChild = () => {
      try {
        child.kill('SIGKILL');
      } catch {
        // It may have already exited.
      }
    };
    const terminate = (error, reason) => {
      if (settled || terminationError) return;
      terminationError = error;
      try { onTerminate?.({ error, reason }); } catch {}
      killChild();
    };
    const onAbort = () => {
      const error = signal?.reason instanceof Error
        ? signal.reason
        : Object.assign(new Error('Операция отменена.'), { name: 'AbortError' });
      terminate(error, 'abort');
    };
    const timer = setTimeout(() => {
      terminate(new Error(`Превышено время ожидания приложения Office (${formatTimeoutDuration(timeoutMs)}).`), 'timeout');
    }, timeoutMs);
    child.stdout.on('data', (chunk) => {
      const text = chunk.toString();
      stdout += text;
      onStdout?.(text);
    });
    child.stderr.on('data', (chunk) => {
      const text = chunk.toString();
      stderr += text;
      onStderr?.(text);
    });
    child.on('error', (error) => finish(error));
    child.on('close', (code) => {
      if (terminationError) {
        finish(terminationError);
      } else if (code === 0) {
        finish(null, { stdout, stderr });
      } else {
        finish(new Error((stderr || stdout || `Код завершения ${code}`).trim().slice(-1200)));
      }
    });
    if (signal?.aborted) onAbort();
    else signal?.addEventListener('abort', onAbort, { once: true });
  });
}

async function windowsRegistryCandidates() {
  if (!isWindows) return [];
  const registryKeys = [
    'HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\soffice.exe',
    'HKLM\\SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\App Paths\\soffice.exe',
    'HKCU\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\soffice.exe',
  ];
  const candidates = [];
  for (const key of registryKeys) {
    try {
      const { stdout } = await runProcess('reg.exe', ['query', key, '/ve'], 3000);
      const match = stdout.match(/REG_SZ\s+([^\r\n]+)/i);
      if (match?.[1]) candidates.push(match[1].trim().replace(/^['"]|['"]$/g, ''));
    } catch {
      // The key may not exist or may not be readable; try the remaining locations.
    }
  }
  return candidates;
}

let officeDetection;
async function findLibreOffice(refresh = false) {
  if (refresh || !officeDetection) {
    officeDetection = (async () => {
      const candidates = [...libreOfficeCandidates, ...(await windowsRegistryCandidates())];
      for (const candidate of [...new Set(candidates)]) {
        if (isWindows && path.isAbsolute(candidate)) {
          try {
            if ((await stat(candidate)).isFile()) return { available: true, executable: candidate };
          } catch {
            // Continue with PATH and registry candidates if this location is absent.
          }
        }
        try {
          await runProcess(candidate, ['--headless', '--version'], 15000);
          return { available: true, executable: candidate };
        } catch {
          // Try the next common executable name or path.
        }
      }
      return { available: false, executable: null };
    })();
  }
  const detection = officeDetection;
  const result = await detection;
  if (!result.available && officeDetection === detection) officeDetection = null;
  return result;
}

let wordDetection;
async function findMicrosoftWord(refresh = false) {
  if (!isWindows) return { available: false };
  if (refresh || !wordDetection) {
    wordDetection = (async () => {
      const diagnosticId = createOfficeDiagnosticId('word-probe');
      const diagnostics = createOfficeDiagnosticReporter('Word capability probe', diagnosticId);
      const startedAt = performance.now();
      const script = "$ErrorActionPreference='Stop'; $word=$null; try { [Console]::Error.WriteLine('DOCX_SIGN_OFFICE_DIAG engine=Word stage=probe-launch-start'); $word=New-Object -ComObject Word.Application; $word.Visible=$false; $word.DisplayAlerts=0; [Console]::Error.WriteLine('DOCX_SIGN_OFFICE_DIAG engine=Word stage=probe-launch-done'); Write-Output 'WORD_AVAILABLE' } catch { [Console]::Error.WriteLine([string]$_.Exception.Message); exit 1 } finally { if($null -ne $word) { [Console]::Error.WriteLine('DOCX_SIGN_OFFICE_DIAG engine=Word stage=probe-quit-start'); try { [void]$word.Quit(0) } catch {}; try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}; [Console]::Error.WriteLine('DOCX_SIGN_OFFICE_DIAG engine=Word stage=probe-quit-done') } }";
      logOfficeDiagnostic(diagnosticId, 'stage=probe-start timeout_ms=30000');
      try {
        const { stdout } = await runProcess('powershell.exe', [
          '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-Command', script,
        ], 30000, { onStderr: diagnostics.onStderr });
        const available = stdout.includes('WORD_AVAILABLE');
        logOfficeDiagnostic(diagnosticId, `stage=probe-done elapsed_ms=${elapsedOfficeDiagnosticMs(startedAt)} available=${available}`);
        return { available };
      } catch (error) {
        logOfficeDiagnostic(diagnosticId, `stage=probe-failed elapsed_ms=${elapsedOfficeDiagnosticMs(startedAt)} error_name=${error.name || 'Error'} last_stage=${diagnostics.latest() || 'unknown'}`);
        return { available: false };
      }
    })();
  }
  const detection = wordDetection;
  const result = await detection;
  if (!result.available && wordDetection === detection) wordDetection = null;
  return result;
}

let powerPointDetection;
async function findMicrosoftPowerPoint(refresh = false) {
  if (!isWindows) return { available: false };
  if (refresh || !powerPointDetection) {
    powerPointDetection = (async () => {
      const script = "$ErrorActionPreference='Stop'; $app=$null; try { $app=New-Object -ComObject PowerPoint.Application; $app.Visible=0; $app.DisplayAlerts=1; Write-Output 'POWERPOINT_AVAILABLE' } catch { [Console]::Error.WriteLine([string]$_.Exception.Message); exit 1 } finally { if($null -ne $app) { try { $app.Quit() } catch {}; try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}; [GC]::Collect(); [GC]::WaitForPendingFinalizers() } }";
      try {
        const { stdout } = await runProcess('powershell.exe', [
          '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-Command', script,
        ], 30000);
        return { available: stdout.includes('POWERPOINT_AVAILABLE') };
      } catch {
        return { available: false };
      }
    })();
  }
  const detection = powerPointDetection;
  const result = await detection;
  if (!result.available && powerPointDetection === detection) powerPointDetection = null;
  return result;
}

function sendJson(response, status, body) {
  response.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'cache-control': 'no-store',
    'access-control-allow-origin': '*',
  });
  response.end(JSON.stringify(body));
}

async function readRequestBody(request, maxBytes = 150 * 1024 * 1024) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > maxBytes) {
      const limitMb = Math.floor(maxBytes / 1024 / 1024);
      throw Object.assign(new Error(`Переданные данные превышают лимит ${limitMb} МБ.`), { statusCode: 413 });
    }
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

function cleanFilename(rawName) {
  const normalized = String(rawName || 'document.docx').replace(/\\/g, '/');
  const base = path.basename(normalized).replace(/[\u0000-\u001f]/g, '').trim();
  if (!base || base === '.' || base === '..') return 'document.docx';
  return base;
}

export function isSameOriginLocalRequest(request) {
  const origin = request.headers.origin;
  const host = request.headers.host;
  if (!origin || !host) return false;
  try {
    const parsed = new URL(origin);
    const hostname = parsed.hostname.toLowerCase().replace(/^\[|\]$/g, '');
    const isLoopback = ['localhost', '127.0.0.1', '::1'].includes(hostname) || hostname.endsWith('.localhost');
    return isLoopback && parsed.host.toLowerCase() === host.toLowerCase();
  } catch {
    return false;
  }
}

export function normalizeOfficeFileManifest(payload) {
  const rootName = typeof payload?.rootName === 'string' ? payload.rootName.trim() : '';
  if (!rootName || rootName.length > 255 || /[\\/:\u0000-\u001f]/.test(rootName) || rootName === '.' || rootName === '..') {
    throw new Error('Не удалось безопасно определить выбранную папку. Выберите её заново.');
  }
  if (!Array.isArray(payload?.files) || payload.files.length < 1 || payload.files.length > 20000) {
    throw new Error('Список файлов пуст или слишком велик для проверки.');
  }

  const seen = new Set();
  const files = [];
  for (const entry of payload.files) {
    const rawPath = typeof entry?.path === 'string' ? entry.path : '';
    const relativePath = rawPath.replace(/\\/g, '/');
    const parts = relativePath.split('/');
    if (!relativePath || relativePath.length > 4096 || relativePath.startsWith('/')
      || /^[a-z]:/i.test(relativePath)
      || parts.some((part) => !part || part === '.' || part === '..' || part.includes(':') || /[\u0000-\u001f]/.test(part))) {
      throw new Error('Список содержит некорректный путь к файлу.');
    }
    const extension = path.posix.extname(relativePath).toLowerCase();
    if (!unblockOfficeExtensions.has(extension)) throw new Error('Список содержит неподдерживаемый тип файла.');
    const size = Number(entry.size);
    const lastModified = Number(entry.lastModified);
    if (!Number.isSafeInteger(size) || size < 0) throw new Error('Список содержит некорректный размер файла.');
    if (!Number.isSafeInteger(lastModified) || lastModified < 0) throw new Error('Список содержит некорректную дату изменения файла.');
    const key = relativePath.toLocaleLowerCase('en-US');
    if (seen.has(key)) continue;
    seen.add(key);
    files.push({ path: relativePath, size, lastModified });
  }
  if (!files.length) throw new Error('Нет поддерживаемых файлов для проверки.');
  return { rootName, files };
}

async function convertBufferToDocx(buffer, filename, executable, { signal } = {}) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  const sourceFormat = extension.slice(1).toUpperCase();
  if (!WORD_DOCX_CONVERSION_EXTENSIONS.includes(extension.slice(1))) {
    throw new Error('Для преобразования в DOCX поддерживаются форматы DOC и ODT.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-word-source-'));
  const profileDir = path.join(directory, 'lo-profile');
  const inputPath = path.join(directory, filename);
  const outputBaseName = path.basename(filename).slice(0, -filenameExtension.length);
  const outputPath = path.join(directory, `${outputBaseName}.docx`);
  try {
    await writeFile(inputPath, buffer);
    const profileUrl = pathToFileURL(profileDir).href;
    await runProcess(executable, [
      '--headless',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
      '--convert-to',
      'docx',
      '--outdir',
      directory,
      inputPath,
    ], OFFICE_CONVERSION_TIMEOUT_MS, { signal });
    const docx = await readFile(outputPath).catch(() => null);
    if (!docx || docx.length < 100) {
      throw new Error(`LibreOffice не создал DOCX из ${sourceFormat}. Проверьте, что файл не повреждён и не защищён паролем.`);
    }
    const packageZip = await JSZip.loadAsync(docx);
    if (!packageZip.file('word/document.xml')) {
      throw new Error('Преобразованный файл не содержит документа Word (word/document.xml).');
    }
    return docx;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBufferToDocxWithWord(buffer, filename, { signal, diagnosticId } = {}) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  const sourceFormat = extension.slice(1).toUpperCase();
  if (!WORD_DOCX_CONVERSION_EXTENSIONS.includes(extension.slice(1))) {
    throw new Error('Microsoft Word поддерживает преобразование в DOCX только для файлов DOC и ODT.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-word-source-'));
  const inputPath = path.join(directory, filename);
  const outputPath = path.join(directory, `${path.basename(filename).slice(0, -filenameExtension.length)}.docx`);
  const scriptPath = path.join(directory, 'convert-word-source-to-docx.ps1');
  const diagnostics = createOfficeDiagnosticReporter('Word DOCX', diagnosticId);
  try {
    await writeFile(inputPath, buffer);
    await writeFile(scriptPath, wordDocxConversionScript, 'utf8');
    try {
      await runProcess('powershell.exe', [
        '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-File', scriptPath,
        '-InputPath', inputPath, '-OutputPath', outputPath,
      ], OFFICE_CONVERSION_TIMEOUT_MS, { signal, onStderr: diagnostics.onStderr });
    } catch (error) {
      if (signal?.aborted) throw error;
      const lastStage = diagnostics.latest();
      throw new Error(lastStage ? `${error.message} Последний этап Word: ${lastStage}.` : error.message);
    }
    const docx = await readFile(outputPath).catch(() => null);
    if (!docx || docx.length < 100) {
      throw new Error(`Microsoft Word не создал DOCX из ${sourceFormat}. Проверьте, что файл не повреждён и не защищён паролем.`);
    }
    const packageZip = await JSZip.loadAsync(docx);
    if (!packageZip.file('word/document.xml')) {
      throw new Error('Преобразованный файл не содержит документа Word (word/document.xml).');
    }
    return docx;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBufferToPdf(
  buffer,
  filename,
  executable,
  { signal, timeoutMs = OFFICE_CONVERSION_TIMEOUT_MS } = {},
) {
  const filenameExtension = path.extname(filename);
  const extension = filenameExtension.toLowerCase();
  if (!LIBREOFFICE_PDF_EXTENSIONS.includes(extension.slice(1))) {
    throw new Error('Поддерживаются только DOCX, ODT, ODP, PPTX и PPT.');
  }
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-export-'));
  const profileDir = path.join(directory, 'lo-profile');
  const inputPath = path.join(directory, filename);
  const outputBaseName = path.basename(filename).slice(0, -filenameExtension.length);
  const outputPath = path.join(directory, `${outputBaseName}.pdf`);
  try {
    await writeFile(inputPath, buffer);
    const profileUrl = pathToFileURL(profileDir).href;
    await runProcess(executable, [
      '--headless',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
      '--convert-to',
      'pdf',
      '--outdir',
      directory,
      inputPath,
    ], timeoutMs, { signal });
    const pdf = await readFile(outputPath).catch(() => null);
    if (!pdf || pdf.length < 100) throw new Error('LibreOffice не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.');
    return pdf;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBufferToWordPdf(buffer, filename, { signal, diagnosticId } = {}) {
  if (path.extname(filename).toLowerCase() !== '.docx') {
    throw new Error('Microsoft Word создаёт PDF непосредственно из DOCX; ODT и презентации требуют соответствующего этапа конвертации.');
  }
  const [result] = await convertBatchBuffersToWordPdfs([
    { id: '0000', filename: '0000.docx', buffer },
  ], { signal, diagnosticId });
  if (!result?.pdf) throw new Error(result?.error || 'Microsoft Word не создал PDF.');
  return result.pdf;
}

async function convertWordPdfBatchOnce(inputs, {
  signal,
  timeoutMs = OFFICE_CONVERSION_TIMEOUT_MS,
  diagnosticId = createOfficeDiagnosticId('word-pdf'),
  attempt = 'batch',
} = {}) {
  if (!inputs.length) return [];
  const operationStartedAt = performance.now();
  const operationLabel = `engine=Word PDF attempt=${attempt}`;
  const inputBytes = inputs.reduce((total, input) => total + input.buffer.length, 0);
  logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=staging-start file_count=${inputs.length} input_bytes=${inputBytes} timeout_ms=${timeoutMs}`);
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-word-pdf-'));
  const inputDirectory = path.join(directory, 'input');
  const outputDirectory = path.join(directory, 'output');
  const useWindowsScriptHost = isWindows && process.env.DOCX_SIGN_WORD_COM_HOST !== 'powershell';
  const scriptPath = path.join(directory, useWindowsScriptHost ? 'convert-word-pdf.vbs' : 'convert-word-pdf.ps1');
  try {
    await Promise.all([mkdir(inputDirectory), mkdir(outputDirectory)]);
    for (const input of inputs) {
      if (path.extname(input.filename).toLowerCase() !== '.docx' || !/^\d{4}$/.test(input.id)) {
        throw new Error('Microsoft Word принимает только DOCX с корректным идентификатором пакета.');
      }
      await writeFile(path.join(inputDirectory, `${input.id}.docx`), input.buffer);
    }
    await writeFile(scriptPath, useWindowsScriptHost ? wordPdfVbsBatchScript : wordPdfBatchScript, 'utf8');
    logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=staging-done elapsed_ms=${elapsedOfficeDiagnosticMs(operationStartedAt)} input_bytes=${inputBytes}`);

    const diagnostics = createOfficeDiagnosticReporter('Word PDF', diagnosticId);
    let manifest = { files: {} };
    let batchError = null;
    const processStartedAt = performance.now();
    let outputWatchInFlight = false;
    const outputWatchTimer = setInterval(() => {
      if (outputWatchInFlight) return;
      outputWatchInFlight = true;
      void Promise.all(inputs.map(async (input) => {
        try {
          const outputStat = await stat(path.join(outputDirectory, `${input.id}.pdf`));
          return `${input.id}:${outputStat.size}`;
        } catch {
          return `${input.id}:missing`;
        }
      })).then((files) => {
        logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=output-watch elapsed_ms=${elapsedOfficeDiagnosticMs(processStartedAt)} files=${files.join(',')}`);
      }).catch((error) => {
        logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=output-watch-failed elapsed_ms=${elapsedOfficeDiagnosticMs(processStartedAt)} error_name=${error.name || 'Error'}`);
      }).finally(() => {
        outputWatchInFlight = false;
      });
    }, 3000);
    outputWatchTimer.unref?.();
    logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=process-start timeout_ms=${timeoutMs}`);
    try {
      const processCommand = useWindowsScriptHost ? 'cscript.exe' : 'powershell.exe';
      const processArgs = useWindowsScriptHost
        ? ['//NoLogo', scriptPath, inputDirectory, outputDirectory]
        : [
            '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-File', scriptPath,
            '-InputDirectory', inputDirectory, '-OutputDirectory', outputDirectory,
          ];
      const { stdout } = await runProcess(processCommand, processArgs, timeoutMs, {
        signal,
        onStderr: diagnostics.onStderr,
        onTerminate: ({ reason }) => {
          const ownedWordPid = diagnostics.ownedWordPid();
          if (ownedWordPid > 0) {
            logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=owned-word-terminate-start pid=${ownedWordPid} reason=${reason}`);
            terminateOwnedWordProcess(ownedWordPid, diagnosticId, operationLabel, reason);
          } else {
            logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=owned-word-terminate-skipped reason=no-owned-word-pid termination=${reason}`);
          }
        },
      });
      logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=process-done elapsed_ms=${elapsedOfficeDiagnosticMs(processStartedAt)}`);
      const manifestStartedAt = performance.now();
      try {
        manifest = JSON.parse(stdout.trim());
        logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=manifest-parse-done elapsed_ms=${elapsedOfficeDiagnosticMs(manifestStartedAt)}`);
      } catch {
        batchError = new Error('Microsoft Word не вернул отчёт о создании PDF.');
        logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=manifest-parse-failed elapsed_ms=${elapsedOfficeDiagnosticMs(manifestStartedAt)}`);
      }
    } catch (error) {
      if (signal?.aborted) throw error;
      const lastStage = diagnostics.latest();
      batchError = new Error(lastStage ? `${error.message} Последний этап Word: ${lastStage}.` : error.message);
      logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=process-failed elapsed_ms=${elapsedOfficeDiagnosticMs(processStartedAt)} timeout_ms=${timeoutMs} last_stage="${lastStage || 'unknown'}"`);
    } finally {
      clearInterval(outputWatchTimer);
    }

    const results = [];
    const resultsStartedAt = performance.now();
    for (const input of inputs) {
      const record = manifest.files?.[input.id];
      const outputPath = path.join(outputDirectory, `${input.id}.pdf`);
      const readStartedAt = performance.now();
      const pdf = await readFile(outputPath).catch(() => null);
      const ok = Boolean(pdf && pdf.length >= 100);
      logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=read-result file=${input.id} elapsed_ms=${elapsedOfficeDiagnosticMs(readStartedAt)} ok=${ok} pdf_bytes=${ok ? pdf.length : 0}`);
      results.push(ok
        ? { id: input.id, pdf, error: null }
        : { id: input.id, pdf: null, error: record?.error || batchError?.message || 'Microsoft Word не создал PDF. Проверьте документ и установку Office.' });
    }
    logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=results-read-done elapsed_ms=${elapsedOfficeDiagnosticMs(resultsStartedAt)} success_count=${results.filter((result) => result.pdf).length} failure_count=${results.filter((result) => !result.pdf).length}`);
    return results;
  } finally {
    const cleanupStartedAt = performance.now();
    await rm(directory, { recursive: true, force: true }).catch(() => {});
    logOfficeDiagnostic(diagnosticId, `${operationLabel} stage=cleanup-done elapsed_ms=${elapsedOfficeDiagnosticMs(cleanupStartedAt)} total_ms=${elapsedOfficeDiagnosticMs(operationStartedAt)}`);
  }
}

async function convertBatchBuffersToWordPdfs(inputs, { signal, diagnosticId = createOfficeDiagnosticId('word-pdf') } = {}) {
  if (!inputs.length) return [];
  const batchStartedAt = performance.now();
  logOfficeDiagnostic(diagnosticId, `engine=Word PDF stage=batch-start file_count=${inputs.length} batch_timeout_ms=${OFFICE_CONVERSION_TIMEOUT_MS} retry_timeout_ms=${OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS}`);
  const results = await convertWordPdfBatchOnce(inputs, { signal, diagnosticId, attempt: 'batch' });
  for (let index = 0; index < results.length; index += 1) {
    if (results[index].pdf) continue;
    if (signal?.aborted) throw signal.reason || new Error('Операция отменена.');
    const retryStartedAt = performance.now();
    logOfficeDiagnostic(diagnosticId, `engine=Word PDF stage=retry-start file=${inputs[index].id} timeout_ms=${OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS}`);
    const [retry] = await convertWordPdfBatchOnce([inputs[index]], {
      signal,
      timeoutMs: OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS,
      diagnosticId,
      attempt: `retry-${inputs[index].id}`,
    });
    if (retry?.pdf) results[index] = retry;
    else results[index].error = retry?.error || results[index].error;
    logOfficeDiagnostic(diagnosticId, `engine=Word PDF stage=retry-done file=${inputs[index].id} elapsed_ms=${elapsedOfficeDiagnosticMs(retryStartedAt)} ok=${Boolean(retry?.pdf)}`);
  }
  logOfficeDiagnostic(diagnosticId, `engine=Word PDF stage=batch-results-done elapsed_ms=${elapsedOfficeDiagnosticMs(batchStartedAt)} success_count=${results.filter((result) => result.pdf).length} failure_count=${results.filter((result) => !result.pdf).length}`);
  return results;
}

async function convertPowerPointPdfBatchOnce(inputs, { signal, timeoutMs = OFFICE_CONVERSION_TIMEOUT_MS } = {}) {
  if (!inputs.length) return [];
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-powerpoint-pdf-'));
  const inputDirectory = path.join(directory, 'input');
  const outputDirectory = path.join(directory, 'output');
  const scriptPath = path.join(directory, 'convert-powerpoint-pdf.ps1');
  try {
    await Promise.all([mkdir(inputDirectory), mkdir(outputDirectory)]);
    for (const input of inputs) {
      const extension = path.extname(input.filename).toLowerCase().slice(1);
      if (!PRESENTATION_EXTENSIONS.includes(extension) || !/^\d{4}$/.test(input.id)) {
        throw new Error('Microsoft PowerPoint принимает только PPT, PPTX и ODP с корректным идентификатором пакета.');
      }
      await writeFile(path.join(inputDirectory, `${input.id}.${extension}`), input.buffer);
    }
    await writeFile(scriptPath, powerPointPdfBatchScript, 'utf8');
    let manifest = { files: {} };
    let batchError = null;
    try {
      const { stdout } = await runProcess('powershell.exe', [
        '-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-File', scriptPath,
        '-InputDirectory', inputDirectory, '-OutputDirectory', outputDirectory,
      ], timeoutMs, { signal });
      try {
        manifest = JSON.parse(stdout.trim());
      } catch {
        batchError = new Error('Microsoft PowerPoint не вернул отчёт о создании PDF.');
      }
    } catch (error) {
      if (signal?.aborted) throw error;
      batchError = error;
    }

    const results = [];
    for (const input of inputs) {
      const record = manifest.files?.[input.id];
      const outputPath = path.join(outputDirectory, `${input.id}.pdf`);
      const pdf = await readFile(outputPath).catch(() => null);
      results.push(pdf && pdf.length >= 100
        ? { id: input.id, pdf, error: null }
        : { id: input.id, pdf: null, error: record?.error || batchError?.message || 'Microsoft PowerPoint не создал PDF. Проверьте презентацию и установку Office.' });
    }
    return results;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

async function convertBatchBuffersToPowerPointPdfs(inputs, { signal } = {}) {
  const results = await convertPowerPointPdfBatchOnce(inputs, { signal });
  for (let index = 0; index < results.length; index += 1) {
    if (results[index].pdf) continue;
    if (signal?.aborted) throw signal.reason || new Error('Операция отменена.');
    const [retry] = await convertPowerPointPdfBatchOnce([inputs[index]], {
      signal,
      timeoutMs: OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS,
    });
    if (retry?.pdf) results[index] = retry;
    else results[index].error = retry?.error || results[index].error;
  }
  return results;
}

async function convertBufferToPowerPointPdf(buffer, filename, { signal } = {}) {
  const extension = path.extname(filename).toLowerCase().slice(1);
  if (!PRESENTATION_EXTENSIONS.includes(extension)) {
    throw new Error('Microsoft PowerPoint принимает только файлы PPT, PPTX и ODP.');
  }
  const [result] = await convertBatchBuffersToPowerPointPdfs([
    { id: '0000', filename: `0000.${extension}`, buffer },
  ], { signal });
  if (!result?.pdf) throw new Error(result?.error || 'Microsoft PowerPoint не создал PDF.');
  return result.pdf;
}

async function convertBatchBuffersToPdfsWithEngine(inputs, { engine, libreOffice, powerPoint }, { signal, diagnosticId } = {}) {
  if (engine !== 'word') return convertBatchBuffersToPdfs(inputs, libreOffice.executable, { signal });
  const wordInputs = inputs.filter((input) => path.extname(input.filename).toLowerCase() === '.docx');
  const nonDocxInputs = inputs.filter((input) => path.extname(input.filename).toLowerCase() !== '.docx');
  const resultsById = new Map();
  for (const result of await convertBatchBuffersToWordPdfs(wordInputs, { signal, diagnosticId })) {
    resultsById.set(result.id, result);
  }

  if (nonDocxInputs.length && libreOffice.available) {
    for (const result of await convertBatchBuffersToPdfs(nonDocxInputs, libreOffice.executable, { signal })) {
      resultsById.set(result.id, result);
    }
  } else if (nonDocxInputs.length) {
    const odtInputs = nonDocxInputs.filter((input) => path.extname(input.filename).toLowerCase() === '.odt');
    const presentationInputs = nonDocxInputs.filter((input) => PRESENTATION_EXTENSIONS.includes(path.extname(input.filename).toLowerCase().slice(1)));
    const unsupportedInputs = nonDocxInputs.filter((input) => !odtInputs.includes(input) && !presentationInputs.includes(input));

    for (const input of odtInputs) {
      try {
        const docx = await convertBufferToDocxWithWord(input.buffer, input.filename, { signal, diagnosticId });
        const pdf = await convertBufferToWordPdf(docx, 'converted.docx', { signal });
        resultsById.set(input.id, { id: input.id, pdf, error: null });
      } catch (error) {
        if (signal?.aborted) throw error;
        resultsById.set(input.id, { id: input.id, pdf: null, error: error.message || 'Microsoft Word не создал PDF из ODT.' });
      }
    }
    const presentationPdfEngine = resolvePresentationPdfEngine({
      libreOffice: libreOffice.available,
      wordSelected: engine === 'word',
      powerPoint: powerPoint.available,
    });
    if (presentationInputs.length && presentationPdfEngine === 'powerpoint') {
      for (const result of await convertBatchBuffersToPowerPointPdfs(presentationInputs, { signal })) {
        resultsById.set(result.id, result);
      }
    } else {
      for (const input of presentationInputs) {
        resultsById.set(input.id, {
          id: input.id,
          pdf: null,
          error: 'Для PDF презентаций при отсутствии LibreOffice установите Microsoft PowerPoint.',
        });
      }
    }
    for (const input of unsupportedInputs) {
      resultsById.set(input.id, {
        id: input.id,
        pdf: null,
        error: 'Для этого типа файла выбранный PDF-движок не поддерживается.',
      });
    }
  }

  return inputs.map((input) => resultsById.get(input.id) || {
    id: input.id,
    pdf: null,
    error: 'Для этого типа файла выбранный PDF-движок не поддерживается.',
  });
}

async function convertBatchBuffersToPdfs(inputs, executable, { signal } = {}) {
  if (!inputs.length) return [];
  const directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-pdf-batch-'));
  const profileDir = path.join(directory, 'lo-profile');
  try {
    const staged = [];
    for (const input of inputs) {
      const extension = path.extname(input.filename).toLowerCase();
      if (!LIBREOFFICE_PDF_EXTENSIONS.includes(extension.slice(1)) || !/^\d{4}$/.test(input.id)) {
        throw new Error('Некорректный файл в PDF-пакете.');
      }
      const inputPath = path.join(directory, `${input.id}${extension}`);
      const outputPath = path.join(directory, `${input.id}.pdf`);
      await writeFile(inputPath, input.buffer);
      staged.push({ ...input, inputPath, outputPath });
    }

    const profileUrl = pathToFileURL(profileDir).href;
    const args = [
      '--headless',
      '--nologo',
      '--nodefault',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
      '--convert-to',
      'pdf',
      '--outdir',
      directory,
      ...staged.map((input) => input.inputPath),
    ];
    let conversionError = null;
    try {
      await runProcess(executable, args, OFFICE_CONVERSION_TIMEOUT_MS, { signal });
    } catch (error) {
      if (signal?.aborted) throw error;
      conversionError = error;
    }

    const retryTimeoutMs = /превышено время ожидания/i.test(conversionError?.message || '')
      ? OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MS
      : OFFICE_CONVERSION_TIMEOUT_MS;
    const results = [];
    for (const input of staged) {
      let pdf = await readFile(input.outputPath).catch(() => null);
      let error = conversionError;
      if ((!pdf || pdf.length < 100) && !signal?.aborted) {
        try {
          pdf = await convertBufferToPdf(input.buffer, input.filename, executable, { signal, timeoutMs: retryTimeoutMs });
          error = null;
        } catch (retryError) {
          if (signal?.aborted) throw retryError;
          error = retryError;
        }
      }
      if (pdf && pdf.length >= 100) {
        results.push({ id: input.id, pdf, error: null });
      } else {
        results.push({
          id: input.id,
          pdf: null,
          error: error?.message || 'LibreOffice не создал PDF. Проверьте, что документ не повреждён и не защищён паролем.',
        });
      }
    }
    return results;
  } finally {
    await rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

export function localOfficeApi() {
  const handle = async (request, response, next) => {
    let url;
    try {
      url = new URL(request.url, 'http://localhost');
    } catch {
      next();
      return;
    }

    if (url.pathname === '/api/capabilities' && request.method === 'GET') {
      const diagnosticId = createOfficeDiagnosticId('capabilities');
      const capabilitiesStartedAt = performance.now();
      const refresh = url.searchParams.get('refresh') === '1';
      logOfficeDiagnostic(diagnosticId, `route=capabilities stage=request-start refresh=${refresh}`);
      const [office, word, powerPoint] = await Promise.all([
        findLibreOffice(refresh), findMicrosoftWord(refresh), findMicrosoftPowerPoint(refresh),
      ]);
      const docxEngine = resolveDocxConversionEngine({ libreOffice: office.available, word: word.available });
      const presentationPdfEngine = resolvePresentationPdfEngine({
        libreOffice: office.available,
        wordSelected: word.available,
        powerPoint: powerPoint.available,
      });
      logOfficeDiagnostic(diagnosticId, `route=capabilities stage=request-done elapsed_ms=${elapsedOfficeDiagnosticMs(capabilitiesStartedAt)} libreoffice=${office.available} word=${word.available} powerpoint=${powerPoint.available}`);
      sendJson(response, 200, {
        pdfExport: office.available,
        presentationPdf: Boolean(presentationPdfEngine),
        docxConversion: Boolean(docxEngine),
        docxEngines: { libreoffice: office.available, word: word.available },
        pdfEngines: { libreoffice: office.available, word: word.available, powerpoint: powerPoint.available },
        markOfWebUnblock: isWindows,
        engine: office.available ? 'LibreOffice' : word.available ? 'Microsoft Word' : null,
        hint: office.available
          ? null
          : word.available && powerPoint.available
            ? 'LibreOffice не найден: Microsoft Word выполняет PDF документов и DOC/ODT → DOCX, а Microsoft PowerPoint — PDF презентаций.'
            : word.available
              ? 'LibreOffice не найден: Microsoft Word доступен для PDF документов и DOC/ODT → DOCX. Для PDF презентаций установите Microsoft PowerPoint.'
              : powerPoint.available
                ? 'LibreOffice и Microsoft Word не найдены. PowerPoint обнаружен, но для PDF-маршрутизации через него нужен выбранный Microsoft Word; установите Word или LibreOffice.'
                : 'Microsoft Word и LibreOffice не найдены. Установите LibreOffice либо Microsoft Word; для PDF презентаций без LibreOffice понадобится Microsoft PowerPoint.',
      });
      return;
    }

    if (url.pathname === '/api/unblock-office-files' && request.method === 'POST') {
      if (!isWindows) {
        sendJson(response, 501, { error: 'Проверка отметки Zone.Identifier доступна только в локальном приложении для Windows.' });
        return;
      }
      if (!isSameOriginLocalRequest(request)) {
        sendJson(response, 403, { error: 'Запрос проверки должен прийти из локального приложения.' });
        return;
      }

      let body;
      let manifest;
      try {
        body = await readRequestBody(request, 8 * 1024 * 1024);
        manifest = normalizeOfficeFileManifest(JSON.parse(body.toString('utf8')));
      } catch (error) {
        if (response.destroyed) return;
        sendJson(response, error.statusCode || 400, { error: error.message || 'Некорректный список файлов.' });
        return;
      }

      let directory;
      try {
        directory = await mkdtemp(path.join(os.tmpdir(), 'docx-sign-unblock-'));
        const manifestPath = path.join(directory, 'selected-files.json');
        await writeFile(manifestPath, JSON.stringify(manifest), 'utf8');
        const { stdout } = await runProcess('powershell.exe', [
          '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File',
          unblockOfficeFilesScriptPath, '-ManifestPath', manifestPath,
        ], 5 * 60 * 1000);
        if (response.destroyed) return;
        let result;
        try {
          result = JSON.parse(stdout.trim());
        } catch {
          throw new Error('Локальная проверка не вернула корректный результат.');
        }
        sendJson(response, 200, result);
      } catch (error) {
        if (!response.destroyed) sendJson(response, 500, { error: error.message || 'Не удалось запустить локальную проверку файлов.' });
      } finally {
        if (directory) await rm(directory, { recursive: true, force: true }).catch(() => {});
      }
      return;
    }

    if (url.pathname === '/api/convert-to-docx' && request.method === 'POST') {
      const diagnosticId = getOfficeDiagnosticId(request);
      const requestStartedAt = performance.now();
      const filename = cleanFilename(url.searchParams.get('filename') || 'document.doc');
      const extension = path.extname(filename).toLowerCase().slice(1);
      let diagnosticStage = 'engine-detection';
      logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=request-start format=${extension || 'unknown'}`);
      if (!WORD_DOCX_CONVERSION_EXTENSIONS.includes(extension)) {
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=unsupported-format elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
        sendJson(response, 400, { error: 'Для преобразования в DOCX поддерживаются форматы DOC и ODT.' });
        return;
      }
      const engineDetectionStartedAt = performance.now();
      const office = await findLibreOffice();
      if (response.destroyed) return;
      const word = office.available ? { available: false } : await findMicrosoftWord();
      if (response.destroyed) return;
      const engine = resolveDocxConversionEngine({ libreOffice: office.available, word: word.available });
      if (!engine) {
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=engine-unavailable elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
        sendJson(response, 503, { error: 'Для преобразования DOC и ODT в DOCX нужен LibreOffice или Microsoft Word. Установите один из них на компьютере, где запущено приложение.' });
        return;
      }
      logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=engine-detection-done elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)} engine=${engine}`);
      const controller = new AbortController();
      const abortIfDisconnected = () => {
        if (!response.writableEnded && !controller.signal.aborted) {
          controller.abort(Object.assign(new Error('Клиент остановил обработку.'), { name: 'AbortError' }));
        }
      };
      response.on('close', abortIfDisconnected);
      request.on('aborted', abortIfDisconnected);
      let body;
      diagnosticStage = 'request-body-read';
      const bodyReadStartedAt = performance.now();
      try {
        body = await readRequestBody(request);
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=request-body-read-done elapsed_ms=${elapsedOfficeDiagnosticMs(bodyReadStartedAt)} request_bytes=${body.length}`);
      } catch (error) {
        if (response.destroyed) return;
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=request-body-read-failed elapsed_ms=${elapsedOfficeDiagnosticMs(bodyReadStartedAt)} error_name=${error.name || 'Error'}`);
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=request-body-empty elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
        sendJson(response, 400, { error: 'Получен пустой файл DOC/ODT.' });
        return;
      }
      try {
        diagnosticStage = 'conversion';
        const conversionStartedAt = performance.now();
        const docx = engine === 'word'
          ? await convertBufferToDocxWithWord(body, filename, { signal: controller.signal, diagnosticId })
          : await convertBufferToDocx(body, filename, office.executable, { signal: controller.signal });
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=conversion-done elapsed_ms=${elapsedOfficeDiagnosticMs(conversionStartedAt)} output_bytes=${docx.length}`);
        if (controller.signal.aborted || response.destroyed) {
          logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=client-disconnected failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          return;
        }
        diagnosticStage = 'response-write';
        response.writeHead(200, {
          'content-type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          'content-length': docx.length,
          'cache-control': 'no-store',
          'x-conversion-engine': engine === 'word' ? 'Microsoft Word' : 'LibreOffice',
          'access-control-allow-origin': '*',
        });
        response.end(docx);
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=request-done elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=200 response_bytes=${docx.length}`);
      } catch (error) {
        if (controller.signal.aborted || response.destroyed) {
          logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=client-disconnected failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          return;
        }
        logOfficeDiagnostic(diagnosticId, `route=docx-conversion stage=request-failed failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=422 error_name=${error.name || 'Error'}`);
        sendJson(response, 422, { error: error.message || 'Не удалось преобразовать DOC в DOCX.' });
      }
      return;
    }

    if (url.pathname === '/api/convert-to-pdf-batch' && request.method === 'POST') {
      const diagnosticId = getOfficeDiagnosticId(request);
      const requestStartedAt = performance.now();
      const engine = url.searchParams.get('engine') === 'word' ? 'word' : 'libreoffice';
      let diagnosticStage = 'engine-detection';
      logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=request-start engine=${engine}`);
      let office = null;
      const engineDetectionStartedAt = performance.now();
      if (engine === 'libreoffice') {
        office = await findLibreOffice();
        if (response.destroyed) return;
        if (!office.available) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=engine-unavailable elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
          sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
          return;
        }
      } else {
        const word = await findMicrosoftWord();
        if (response.destroyed) return;
        if (!word.available) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=engine-unavailable elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
          sendJson(response, 503, { error: 'Microsoft Word не найден. Установите его на компьютере, где запущено приложение.' });
          return;
        }
      }
      logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=engine-detection-done elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
      const controller = new AbortController();
      const abortIfDisconnected = () => {
        if (!response.writableEnded && !controller.signal.aborted) {
          controller.abort(Object.assign(new Error('Клиент остановил обработку.'), { name: 'AbortError' }));
        }
      };
      response.on('close', abortIfDisconnected);
      request.on('aborted', abortIfDisconnected);

      let body;
      diagnosticStage = 'request-body-read';
      const bodyReadStartedAt = performance.now();
      try {
        body = await readRequestBody(request);
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=request-body-read-done elapsed_ms=${elapsedOfficeDiagnosticMs(bodyReadStartedAt)} request_bytes=${body.length}`);
      } catch (error) {
        if (response.destroyed) return;
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=request-body-read-failed elapsed_ms=${elapsedOfficeDiagnosticMs(bodyReadStartedAt)} error_name=${error.name || 'Error'}`);
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=request-body-empty elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
        sendJson(response, 400, { error: 'Получен пустой PDF-пакет.' });
        return;
      }

      try {
        diagnosticStage = 'zip-load';
        const inputZipStartedAt = performance.now();
        const inputZip = await JSZip.loadAsync(body);
        const entries = Object.values(inputZip.files).filter((entry) => !entry.dir);
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=input-zip-load-done elapsed_ms=${elapsedOfficeDiagnosticMs(inputZipStartedAt)} file_count=${entries.length} zip_bytes=${body.length}`);
        if (entries.length < 1 || entries.length > MAX_PDF_BATCH_FILES) {
          throw Object.assign(new Error(`В одном PDF-пакете должно быть от 1 до ${MAX_PDF_BATCH_FILES} документов.`), { statusCode: 400 });
        }
        const parsedEntries = entries.map((entry) => {
          const match = entry.name.match(/^(\d{4})\.(docx|odt|odp|pptx|ppt)$/i);
          if (!match) throw Object.assign(new Error('Пакет содержит недопустимое имя файла.'), { statusCode: 400 });
          const size = entry._data?.uncompressedSize;
          if (!Number.isFinite(size) || size < 0) {
            throw Object.assign(new Error('Не удалось проверить размер файла в PDF-пакете.'), { statusCode: 400 });
          }
          return { entry, id: match[1], extension: match[2].toLowerCase(), size };
        });
        if (new Set(parsedEntries.map((entry) => entry.id)).size !== parsedEntries.length) {
          throw Object.assign(new Error('PDF-пакет содержит повторяющиеся идентификаторы.'), { statusCode: 400 });
        }
        const declaredSize = parsedEntries.reduce((total, entry) => total + entry.size, 0);
        if (declaredSize > 150 * 1024 * 1024) {
          throw Object.assign(new Error('Общий размер документов в PDF-пакете превышает 150 МБ.'), { statusCode: 413 });
        }

        const inputs = [];
        let extractedSize = 0;
        diagnosticStage = 'zip-extract';
        const extractStartedAt = performance.now();
        for (const { entry, id, extension } of parsedEntries) {
          const buffer = await entry.async('nodebuffer');
          extractedSize += buffer.length;
          if (extractedSize > 150 * 1024 * 1024) {
            throw Object.assign(new Error('Общий размер документов в PDF-пакете превышает 150 МБ.'), { statusCode: 413 });
          }
          inputs.push({ id, filename: `${id}.${extension}`, buffer });
        }
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=input-zip-extract-done elapsed_ms=${elapsedOfficeDiagnosticMs(extractStartedAt)} file_count=${inputs.length} uncompressed_bytes=${extractedSize}`);

        let powerPoint = { available: false };
        if (engine === 'word' && inputs.some((input) => path.extname(input.filename).toLowerCase() !== '.docx')) {
          diagnosticStage = 'secondary-engine-detection';
          const secondaryDetectionStartedAt = performance.now();
          office = await findLibreOffice();
          if (!office.available && inputs.some((input) => PRESENTATION_EXTENSIONS.includes(path.extname(input.filename).toLowerCase().slice(1)))) {
            powerPoint = await findMicrosoftPowerPoint();
          }
          logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=secondary-engine-detection-done elapsed_ms=${elapsedOfficeDiagnosticMs(secondaryDetectionStartedAt)} libreoffice=${office.available} powerpoint=${powerPoint.available}`);
        }
        diagnosticStage = 'conversion';
        const conversionStartedAt = performance.now();
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=conversion-start file_count=${inputs.length} uncompressed_bytes=${extractedSize}`);
        const converted = await convertBatchBuffersToPdfsWithEngine(
          inputs,
          { engine, libreOffice: office || { available: false, executable: null }, powerPoint },
          { signal: controller.signal, diagnosticId },
        );
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=conversion-done elapsed_ms=${elapsedOfficeDiagnosticMs(conversionStartedAt)} success_count=${converted.filter((result) => result.pdf).length} failure_count=${converted.filter((result) => !result.pdf).length}`);
        if (controller.signal.aborted || response.destroyed) return;
        diagnosticStage = 'output-zip';
        const outputZipStartedAt = performance.now();
        const outputZip = new JSZip();
        const manifest = { files: {} };
        for (const result of converted) {
          if (result.pdf) {
            outputZip.file(`${result.id}.pdf`, result.pdf, { binary: true, compression: 'STORE' });
            manifest.files[result.id] = { ok: true };
          } else {
            manifest.files[result.id] = { ok: false, error: result.error };
          }
        }
        outputZip.file('manifest.json', JSON.stringify(manifest));
        const output = await outputZip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=output-zip-done elapsed_ms=${elapsedOfficeDiagnosticMs(outputZipStartedAt)} zip_bytes=${output.length}`);
        if (controller.signal.aborted || response.destroyed) return;
        const conversionEngines = new Set();
        if (engine === 'libreoffice') conversionEngines.add('LibreOffice');
        else {
          const extensions = inputs.map((input) => path.extname(input.filename).toLowerCase().slice(1));
          if (extensions.includes('docx') || (!office?.available && extensions.includes('odt'))) {
            conversionEngines.add('Microsoft Word');
          }
          if (office?.available && extensions.some((extension) => extension !== 'docx')) {
            conversionEngines.add('LibreOffice');
          }
          if (!office?.available && powerPoint.available && extensions.some((extension) => PRESENTATION_EXTENSIONS.includes(extension))) {
            conversionEngines.add('Microsoft PowerPoint');
          }
        }
        diagnosticStage = 'response-write';
        response.writeHead(200, {
          'content-type': 'application/zip',
          'content-length': output.length,
          'cache-control': 'no-store',
          'x-conversion-engine': [...conversionEngines].join('; ') || 'No compatible engine for submitted files',
          'access-control-allow-origin': '*',
        });
        response.end(output);
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=request-done elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=200 response_bytes=${output.length}`);
      } catch (error) {
        if (controller.signal.aborted || response.destroyed) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=client-disconnected failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          return;
        }
        logOfficeDiagnostic(diagnosticId, `route=pdf-batch stage=request-failed failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=${error.statusCode || 422} error_name=${error.name || 'Error'}`);
        sendJson(response, error.statusCode || 422, { error: error.message || 'Не удалось создать PDF-пакет.' });
      }
      return;
    }

    if (url.pathname === '/api/convert-to-pdf' && request.method === 'POST') {
      const diagnosticId = getOfficeDiagnosticId(request);
      const requestStartedAt = performance.now();
      const engine = url.searchParams.get('engine') === 'word' ? 'word' : 'libreoffice';
      const filename = cleanFilename(url.searchParams.get('filename'));
      const extension = path.extname(filename).toLowerCase();
      let diagnosticStage = 'engine-detection';
      logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=request-start engine=${engine} format=${extension.slice(1) || 'unknown'}`);
      const engineDetectionStartedAt = performance.now();
      let office = { available: false, executable: null };
      let powerPoint = { available: false };
      if (engine === 'word') {
        const supportedWordExtensions = new Set(['.docx', '.odt', ...PRESENTATION_EXTENSIONS.map((item) => `.${item}`)]);
        if (!supportedWordExtensions.has(extension)) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=unsupported-format elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          sendJson(response, 400, { error: 'Microsoft Office поддерживает PDF для DOCX, ODT, PPT, PPTX и ODP.' });
          return;
        }
        const word = await findMicrosoftWord();
        if (response.destroyed) return;
        if (!word.available) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=engine-unavailable elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
          sendJson(response, 503, { error: 'Microsoft Word не найден. Установите его на компьютере, где запущено приложение.' });
          return;
        }
        if (extension !== '.docx') {
          office = await findLibreOffice();
          if (response.destroyed) return;
          if (!office.available && PRESENTATION_EXTENSIONS.includes(extension.slice(1))) {
            powerPoint = await findMicrosoftPowerPoint();
            if (response.destroyed) return;
            if (!powerPoint.available) {
              logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=engine-unavailable elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
              sendJson(response, 503, { error: 'Для PDF презентаций при отсутствии LibreOffice нужен Microsoft PowerPoint.' });
              return;
            }
          }
        }
      } else {
        if (!LIBREOFFICE_PDF_EXTENSIONS.includes(extension.slice(1))) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=unsupported-format elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          sendJson(response, 400, { error: 'Поддерживаются только DOCX, ODT, ODP, PPTX и PPT.' });
          return;
        }
        office = await findLibreOffice();
        if (response.destroyed) return;
        if (!office.available) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=engine-unavailable elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
          sendJson(response, 503, { error: 'LibreOffice не найден. Установите его на компьютер, где запущено приложение.' });
          return;
        }
      }
      logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=engine-detection-done elapsed_ms=${elapsedOfficeDiagnosticMs(engineDetectionStartedAt)}`);
      const controller = new AbortController();
      const abortIfDisconnected = () => {
        if (!response.writableEnded && !controller.signal.aborted) {
          controller.abort(Object.assign(new Error('Клиент остановил обработку.'), { name: 'AbortError' }));
        }
      };
      response.on('close', abortIfDisconnected);
      request.on('aborted', abortIfDisconnected);
      let body;
      diagnosticStage = 'request-body-read';
      const bodyReadStartedAt = performance.now();
      try {
        body = await readRequestBody(request);
        logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=request-body-read-done elapsed_ms=${elapsedOfficeDiagnosticMs(bodyReadStartedAt)} request_bytes=${body.length}`);
      } catch (error) {
        if (response.destroyed) return;
        logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=request-body-read-failed elapsed_ms=${elapsedOfficeDiagnosticMs(bodyReadStartedAt)} error_name=${error.name || 'Error'}`);
        sendJson(response, 413, { error: error.message });
        return;
      }
      if (body.length === 0) {
        logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=request-body-empty elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
        sendJson(response, 400, { error: 'Получен пустой файл.' });
        return;
      }
      try {
        diagnosticStage = 'conversion';
        const conversionStartedAt = performance.now();
        let pdf;
        let conversionEngine;
        if (engine === 'word' && extension === '.docx') {
          pdf = await convertBufferToWordPdf(body, filename, { signal: controller.signal, diagnosticId });
          conversionEngine = 'Microsoft Word';
        } else if (engine === 'word' && office.available) {
          pdf = await convertBufferToPdf(body, filename, office.executable, { signal: controller.signal });
          conversionEngine = 'LibreOffice';
        } else if (engine === 'word' && extension === '.odt') {
          const docx = await convertBufferToDocxWithWord(body, filename, { signal: controller.signal, diagnosticId });
          pdf = await convertBufferToWordPdf(docx, 'converted.docx', { signal: controller.signal, diagnosticId });
          conversionEngine = 'Microsoft Word';
        } else if (engine === 'word' && PRESENTATION_EXTENSIONS.includes(extension.slice(1))) {
          pdf = await convertBufferToPowerPointPdf(body, filename, { signal: controller.signal });
          conversionEngine = 'Microsoft PowerPoint';
        } else {
          pdf = await convertBufferToPdf(body, filename, office.executable, { signal: controller.signal });
          conversionEngine = 'LibreOffice';
        }
        logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=conversion-done elapsed_ms=${elapsedOfficeDiagnosticMs(conversionStartedAt)} conversion_engine=${conversionEngine} pdf_bytes=${pdf.length}`);
        if (controller.signal.aborted || response.destroyed) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=client-disconnected failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          return;
        }
        diagnosticStage = 'response-write';
        response.writeHead(200, {
          'content-type': 'application/pdf',
          'content-length': pdf.length,
          'cache-control': 'no-store',
          'x-conversion-engine': conversionEngine,
          'access-control-allow-origin': '*',
        });
        response.end(pdf);
        logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=request-done elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=200 response_bytes=${pdf.length}`);
      } catch (error) {
        if (controller.signal.aborted || response.destroyed) {
          logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=client-disconnected failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)}`);
          return;
        }
        logOfficeDiagnostic(diagnosticId, `route=pdf-single stage=request-failed failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=422 error_name=${error.name || 'Error'}`);
        sendJson(response, 422, { error: error.message || 'Не удалось создать PDF.' });
      }
      return;
    }

    if (url.pathname.startsWith('/api/')) {
      sendJson(response, 404, { error: 'Метод API не найден.' });
      return;
    }
    next();
  };

  return {
    name: 'local-office-conversion-api',
    configureServer(server) {
      server.middlewares.use((request, response, next) => { void handle(request, response, next); });
    },
    configurePreviewServer(server) {
      server.middlewares.use((request, response, next) => { void handle(request, response, next); });
    },
  };
}

export default defineConfig({
  plugins: [localOfficeApi()],
  server: {
    host: '0.0.0.0',
    allowedHosts: true,
  },
  preview: {
    host: '0.0.0.0',
    allowedHosts: true,
  },
  build: {
    target: 'es2022',
    sourcemap: false,
    rollupOptions: {
      output: {
        manualChunks: {
          pdfjs: ['pdfjs-dist'],
          docxPreview: ['docx-preview'],
        },
      },
    },
  },
});
