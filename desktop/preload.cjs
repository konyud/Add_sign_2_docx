const { contextBridge, ipcRenderer, webUtils } = require('electron');

let selectedSourceFolderPath = '';

function parentWindowsPath(value) {
  const rawPath = String(value || '').replace(/\//g, '\\');
  if (/^[a-z]:\\?$/i.test(rawPath)) return `${rawPath.slice(0, 2)}\\`;
  const normalized = rawPath.replace(/\\+$/, '');
  const separator = normalized.lastIndexOf('\\');
  if (separator < 0) return '';
  if (separator === 2 && /^[a-z]:/i.test(normalized)) return `${normalized.slice(0, 3)}`;
  return normalized.slice(0, separator);
}

function getSelectedFolderPath(file) {
  const absoluteFilePath = webUtils.getPathForFile(file);
  const relativeParts = String(file.webkitRelativePath || file.name || '')
    .replace(/\//g, '\\')
    .split('\\')
    .filter(Boolean);
  if (!absoluteFilePath || relativeParts.length < 1) return '';
  let folderPath = parentWindowsPath(absoluteFilePath);
  const parentsAboveSelectedRoot = Math.max(0, relativeParts.length - 2);
  for (let index = 0; index < parentsAboveSelectedRoot; index += 1) {
    folderPath = parentWindowsPath(folderPath);
  }
  if (/^[a-z]:$/i.test(folderPath)) folderPath += '\\';
  return folderPath;
}

document.addEventListener('change', (event) => {
  if (event.target?.id !== 'folderInput') return;
  const selectedFile = event.target.files?.[0];
  if (!selectedFile) {
    selectedSourceFolderPath = '';
    return;
  }
  try {
    selectedSourceFolderPath = getSelectedFolderPath(selectedFile);
  } catch {
    selectedSourceFolderPath = '';
  }
}, true);

contextBridge.exposeInMainWorld('docxSignDesktop', Object.freeze({
  getSelectedSourceFolderPath: () => selectedSourceFolderPath,
  selectOutputDirectory: () => ipcRenderer.invoke('docx-sign:select-output-directory'),
  reserveOutputPath: (directoryId, requestedPath, label) => (
    ipcRenderer.invoke('docx-sign:reserve-output-path', directoryId, requestedPath, label)
  ),
  writeOutputFile: (directoryId, relativePath, bytes) => (
    ipcRenderer.invoke('docx-sign:write-output-file', directoryId, relativePath, bytes)
  ),
  readOutputFile: (directoryId, relativePath) => (
    ipcRenderer.invoke('docx-sign:read-output-file', directoryId, relativePath)
  ),
}));
