import { existsSync } from 'node:fs';
import { stat } from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { runProcess } from './run-process.js';

const isWindows = process.platform === 'win32';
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

let profileCounter = 0;

export function createLibreOfficeEngine({ find = findLibreOffice } = {}) {
  return {
    name: 'LibreOffice',
    async detect(refresh = false) {
      const { available } = await find(refresh);
      return {
        word: available,
        powerPoint: available,
        hint: available ? null : 'LibreOffice не найден на компьютере, где запущено приложение. Установите его или выберите Microsoft Office, затем нажмите «Проверить снова».',
      };
    },
    async run(files, { directory, signal }) {
      const { executable } = await find();
      if (!executable) return { error: new Error('LibreOffice не найден.') };
      // После зависания профиль может остаться занятым, поэтому у каждого запуска он свой.
      profileCounter += 1;
      const profileUrl = pathToFileURL(path.join(directory, `lo-profile-${profileCounter}`)).href;
      const done = () => files.filter((file) => existsSync(file.output)).length;
      try {
        await runProcess(executable, [
          '--headless', '--nologo', '--nodefault', '--nolockcheck',
          `-env:UserInstallation=${profileUrl}`,
          '--convert-to', 'pdf', '--outdir', directory,
          ...files.map((file) => file.input),
        ], () => (files[done()] ?? files.at(-1)).limitMs, { signal, progress: done });
        return {};
      } catch (error) {
        return { error };
      }
    },
  };
}
