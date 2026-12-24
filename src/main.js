import { renderAsync } from 'docx-preview';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import JSZip from 'jszip';
import { generateArchive } from './archive.js';
import { addImagesToDocx, analyzeWordXml, getSupportedImageExtension } from './docx.js';
import { reserveUniqueFilePath, siblingOutputFolderName, writeFileToDirectory } from './output.js';
import { chunkPdfJobs, MAX_PDF_BATCH_BYTES, MAX_PDF_BATCH_FILES } from './pdf-batch.js';
import { buildRunLogCsv, RESCUED, runLogFileName, runStamp } from './report-log.js';
import { createRescueArchive } from './rescue.js';
import { openLocalFolder } from './local-folder.js';
import { chooseLocalFolder } from './folder-dialog.js';
import './style.css';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const $ = (selector) => document.querySelector(selector);
const state = {
  sourceFiles: [],
  docxFiles: [],
  powerPointFiles: [],
  rootName: '',
  folderSelected: false,
  assets: [],
  activeAssetId: null,
  placements: [],
  selectedPlacementId: null,
  cellSelectionMode: false,
  selectedCellAnchor: null,
  tableTargetMappingError: null,
  sampleFile: null,
  wordAnalysis: null,
  docxPages: [],
  pdfDocument: null,
  pdfPaper: null,
  previewMode: null,
  previewPageCount: 1,
  pageIndex: 0,
  zoom: 0.85,
  engines: {},
  engineId: 'libreoffice',
  engineError: '',
  capabilitiesLoading: false,
  processing: false,
  pauseRequested: false,
  paused: false,
  stopRequested: false,
  resumeProcessing: null,
  currentPdfController: null,
  archiveStream: null,
  timerInterval: null,
  timerStartedAt: 0,
  timerAccumulatedMs: 0,
  timerRunning: false,
  progressCompleted: 0,
  progressTotal: 0,
  progressMessage: '',
  pausedProgressMessage: '',
  previewLoading: false,
  renderToken: 0,
  lastZipBlob: null,
  lastZipName: '',
  lastResult: null,
  directSaveRun: false,
  resultLinesShown: { success: 0, issues: 0 },
  omittedResultLines: { success: 0, issues: 0 },
};

const elements = {
  privacyBadge: $('#privacyBadge'),
  privacyMessage: $('#privacyMessage'),
  directSaveOption: $('#directSaveOption'),
  directSaveNote: $('#directSaveNote'),
  folderPathRow: $('#folderPathRow'),
  folderPathInput: $('#folderPathInput'),
  folderPathButton: $('#folderPathButton'),
  folderPathNote: $('#folderPathNote'),
  outputNote: $('#outputNote'),
  folderInput: $('#folderInput'),
  chooseFolderButton: $('#chooseFolderButton'),
  emptyChooseFolderButton: $('#emptyChooseFolderButton'),
  changeFolderButton: $('#changeFolderButton'),
  folderName: $('#folderName'),
  folderHint: $('#folderHint'),
  fileSummary: $('#fileSummary'),
  docxCount: $('#docxCount'),
  pptCount: $('#pptCount'),
  fileDetails: $('#fileDetails'),
  fileDetailsLabel: $('#fileDetailsLabel'),
  supportedFileList: $('#supportedFileList'),
  imageInput: $('#imageInput'),
  addImagesButton: $('#addImagesButton'),
  assetList: $('#assetList'),
  activeAssetHint: $('#activeAssetHint'),
  activeAssetName: $('#activeAssetName'),
  placeImageButton: $('#placeImageButton'),
  placeImageButtonText: $('#placeImageButtonText'),
  keepDocxOption: $('#keepDocxOption'),
  keepDocxNote: $('#keepDocxNote'),
  cellFallbackOption: $('#cellFallbackOption'),
  wordPdfOption: $('#wordPdfOption'),
  powerPointPdfOption: $('#powerPointPdfOption'),
  wordPdfNote: $('#wordPdfNote'),
  powerPointPdfNote: $('#powerPointPdfNote'),
  engineInputs: [...document.querySelectorAll('input[name="pdfEngine"]')],
  engineNote: $('#engineNote'),
  libreOfficeNotice: $('#libreOfficeNotice'),
  libreOfficeNoticeText: $('#libreOfficeNoticeText'),
  refreshPdfButton: $('#refreshPdfButton'),
  sampleSelect: $('#sampleSelect'),
  previewStatus: $('#previewStatus'),
  previewStatusText: $('#previewStatusText'),
  pageControl: $('#pageControl'),
  previousPageButton: $('#previousPageButton'),
  nextPageButton: $('#nextPageButton'),
  currentPageNumber: $('#currentPageNumber'),
  totalPageNumber: $('#totalPageNumber'),
  zoomOutButton: $('#zoomOutButton'),
  zoomInButton: $('#zoomInButton'),
  zoomLabel: $('#zoomLabel'),
  canvasArea: $('#canvasArea'),
  emptyState: $('#emptyState'),
  noDocxState: $('#noDocxState'),
  previewLoading: $('#previewLoading'),
  previewError: $('#previewError'),
  previewErrorTitle: $('#previewErrorTitle'),
  previewErrorText: $('#previewErrorText'),
  retryPreviewButton: $('#retryPreviewButton'),
  previewHost: $('#previewHost'),
  docxStyles: $('#docxStyles'),
  docxPreviewMount: $('#docxPreviewMount'),
  pdfPreviewMount: $('#pdfPreviewMount'),
  placementGuidance: $('#placementGuidance'),
  guidanceText: $('#guidanceText'),
  tableAnchorControls: $('#tableAnchorControls'),
  tableAnchorButton: $('#tableAnchorButton'),
  tableAnchorStatus: $('#tableAnchorStatus'),
  clearTableAnchorButton: $('#clearTableAnchorButton'),
  restorePdfPreviewButton: $('#restorePdfPreviewButton'),
  placementTools: $('#placementTools'),
  placementWidth: $('#placementWidth'),
  placementWidthLabel: $('#placementWidthLabel'),
  deletePlacementButton: $('#deletePlacementButton'),
  placementCount: $('#placementCount'),
  runHint: $('#runHint'),
  processButton: $('#processButton'),
  processButtonText: $('#processButtonText'),
  processButtonArrow: $('#processButtonArrow'),
  processSpinner: $('#processSpinner'),
  resultsPanel: $('#resultsPanel'),
  resultsTitle: $('#resultsTitle'),
  resultsSummary: $('#resultsSummary'),
  progressWrap: $('#progressWrap'),
  progressFill: $('#progressFill'),
  progressLabel: $('#progressLabel'),
  elapsedTime: $('#elapsedTime'),
  batchControls: $('#batchControls'),
  pauseButton: $('#pauseButton'),
  stopButton: $('#stopButton'),
  resultList: $('#resultList'),
  downloadAgainButton: $('#downloadAgainButton'),
  helpButton: $('#helpButton'),
  helpDialog: $('#helpDialog'),
};

function isSupportedDocument(file) {
  const path = file.webkitRelativePath || file.name;
  const parts = path.split('/');
  if (parts.some((part) => part.startsWith('.') || part === '__MACOSX') || file.name.startsWith('~$')) return false;
  const extension = file.name.split('.').pop()?.toLowerCase();
  return ['docx', 'pptx', 'ppt'].includes(extension);
}

function extensionOf(file) {
  return file.name.split('.').pop()?.toLowerCase() || '';
}

function relativePath(file) {
  const path = file.webkitRelativePath || file.name;
  const parts = path.split('/');
  if (parts.length > 1) return parts.slice(1).join('/');
  return file.name;
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 КБ';
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} КБ`;
  return `${(bytes / 1024 / 1024).toFixed(bytes >= 10 * 1024 * 1024 ? 0 : 1)} МБ`;
}

function isLocalAppOrigin() {
  const hostname = window.location.hostname.toLowerCase().replace(/^\[|\]$/g, '');
  return ['localhost', '127.0.0.1', '::1'].includes(hostname) || hostname.endsWith('.localhost');
}

function updatePrivacyNotice() {
  const local = isLocalAppOrigin();
  elements.privacyBadge.dataset.mode = local ? 'local' : 'remote';
  elements.privacyMessage.textContent = local ? 'Обработка локальная' : 'Удалённый сервер';
  elements.privacyBadge.title = local
    ? 'Приложение запущено на localhost. DOCX обрабатываются в браузере; если PDF поддерживается, образец для PDF-предпросмотра и документы для экспорта передаются локальному API на этом же компьютере.'
    : 'DOCX обрабатываются и показываются в браузере. На удалённый сервер файлы отправляются только при явно включённом PDF-экспорте. Для полностью локальной PDF-конвертации запустите приложение на localhost.';
}

function supportsDirectFolderSave() {
  return isLocalAppOrigin();
}

const FOLDER_PATH_KEY = 'signature-tool:folder-path';

function rememberFolderPath(value) {
  try {
    if (value) localStorage.setItem(FOLDER_PATH_KEY, value);
    else localStorage.removeItem(FOLDER_PATH_KEY);
  } catch {
    // Хранилище может быть отключено: путь просто не запомнится.
  }
}

function lastFolderPath() {
  try {
    return localStorage.getItem(FOLDER_PATH_KEY) || '';
  } catch {
    return '';
  }
}

/** Окно выбора папки результата. Возвращает путь или '' при отмене. */
async function pickFolderPath(problem = '') {
  const path = await chooseLocalFolder({ startPath: elements.folderPathInput.value.trim() || lastFolderPath(), sourceName: state.rootName, problem });
  if (path) {
    elements.folderPathInput.value = path;
    rememberFolderPath(path);
    updateDirectSaveOption();
  }
  return path;
}

/** Папка, в которую пишет приложение; браузерная запись — только если у сервера нет API записи. */
async function openResultDirectory() {
  let path = elements.folderPathInput.value.trim();
  try {
    path ||= await pickFolderPath();
  } catch (error) {
    if (error.noApi && typeof window.showDirectoryPicker === 'function') return chooseOutputDirectory();
    throw error;
  }
  while (path) {
    elements.runHint.textContent = 'Проверяем, принимает ли папка файлы…';
    try {
      return await openLocalFolder(path, state.rootName);
    } catch (error) {
      // Папка не принимает файлы: показываем причину и сразу даём выбрать другую.
      path = await pickFolderPath(`${error.message} Обработка не начата — выберите другую папку, например на диске C:.`);
    }
  }
  throw new DOMException('Выбор папки отменён.', 'AbortError');
}

function updateDirectSaveOption() {
  const supported = supportsDirectFolderSave();
  elements.directSaveOption.disabled = !supported || state.processing;
  const siblingName = siblingOutputFolderName(state.rootName);
  const pathGiven = Boolean(elements.folderPathInput.value.trim());
  elements.directSaveNote.textContent = supported
    ? pathGiven ? 'Папка указана ниже — без большого ZIP' : state.folderSelected
      ? `Выберите папку, где лежит «${state.rootName}»; рядом появится «${siblingName}»`
      : 'После выбора исходной папки выберите её родительскую папку для соседней «…_доб»'
    : 'Доступно при запуске на localhost';
  elements.directSaveOption.title = supported
    ? `Сначала выберите родительскую папку исходной «${state.rootName || 'папки'}». Результаты запишутся в соседнюю «${siblingName}» без большого ZIP.`
    : 'Запустите приложение локально на localhost.';
  elements.folderPathRow.hidden = !supported || !elements.directSaveOption.checked;
  elements.folderPathInput.disabled = state.processing;
  elements.folderPathButton.disabled = state.processing;
  elements.folderPathNote.textContent = pathGiven
    ? `Файлы запишет само приложение, в этой папке появится «${siblingName}».`
    : `Нужна папка, где лежит ${state.folderSelected ? `«${state.rootName}»` : 'исходная'}. Если не выбрать, приложение спросит её при запуске обработки.`;
  elements.outputNote.textContent = !elements.directSaveOption.checked
    ? 'Результат — ZIP-архив. Оригиналы не перезаписываются.'
    : pathGiven
      ? `Создастся новая папка «${siblingName}», структура подпапок сохранится.`
      : `Выберите родительскую папку исходной; создастся «${siblingName}», структура подпапок сохранится.`;
}

function showToast(message, kind = 'info') {
  let toast = document.querySelector('.app-toast');
  if (!toast) {
    toast = document.createElement('div');
    toast.className = 'app-toast';
    document.body.appendChild(toast);
  }
  toast.dataset.kind = kind;
  toast.textContent = message;
  toast.classList.add('visible');
  clearTimeout(showToast.timer);
  showToast.timer = setTimeout(() => toast.classList.remove('visible'), 3600);
}

function invalidateResults() {
  if (state.processing) return;
  state.lastZipBlob = null;
  state.lastZipName = '';
  state.lastResult = null;
  elements.resultsPanel.hidden = true;
  elements.downloadAgainButton.hidden = true;
  updateProcessButton();
}

function setPreviewSurface({ empty = false, noDocx = false, loading = false, error = false, host = false } = {}) {
  elements.emptyState.hidden = !empty;
  elements.noDocxState.hidden = !noDocx;
  elements.previewLoading.hidden = !loading;
  elements.previewError.hidden = !error;
  elements.previewHost.hidden = !host;
}

function renderFolderSummary() {
  const count = state.docxFiles.length + state.powerPointFiles.length;
  elements.fileSummary.hidden = !state.folderSelected;
  elements.docxCount.textContent = String(state.docxFiles.length);
  elements.pptCount.textContent = String(state.powerPointFiles.length);
  elements.folderName.textContent = state.rootName || (count ? 'Выбрана папка' : 'Выберите папку');
  elements.folderName.title = state.rootName || '';
  if (count) {
    elements.folderHint.textContent = `${count} поддерживаемых файлов · все подпапки`;
  } else if (state.folderSelected) {
    elements.folderHint.textContent = 'Поддерживаемые DOCX и PowerPoint не найдены';
  } else {
    elements.folderHint.textContent = 'DOCX и PowerPoint, включая подпапки';
  }

  const allFiles = [...state.docxFiles, ...state.powerPointFiles].sort((a, b) => relativePath(a).localeCompare(relativePath(b), 'ru'));
  elements.fileDetails.hidden = allFiles.length === 0;
  elements.fileDetailsLabel.textContent = `Показать список · ${allFiles.length}`;
  elements.supportedFileList.replaceChildren();
  for (const file of allFiles.slice(0, 120)) {
    const item = document.createElement('li');
    const icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    icon.setAttribute('viewBox', '0 0 16 17');
    const shape = document.createElementNS('http://www.w3.org/2000/svg', 'path');
    shape.setAttribute('d', 'M3 1.5h6l4 4v9H3zM9 1.8v4h3.7');
    icon.appendChild(shape);
    const name = document.createElement('span');
    name.className = 'file-detail-name';
    name.textContent = relativePath(file);
    name.title = relativePath(file);
    const size = document.createElement('small');
    size.textContent = formatBytes(file.size);
    item.append(icon, name, size);
    elements.supportedFileList.appendChild(item);
  }
  if (allFiles.length > 120) {
    const more = document.createElement('li');
    more.textContent = `И ещё ${allFiles.length - 120} файлов`;
    elements.supportedFileList.appendChild(more);
  }
}

function renderSampleSelect() {
  elements.sampleSelect.replaceChildren();
  if (state.docxFiles.length === 0) {
    const option = document.createElement('option');
    option.textContent = state.sourceFiles.length ? 'Нет DOCX для предпросмотра' : 'Сначала выберите папку';
    option.value = '';
    elements.sampleSelect.appendChild(option);
    elements.sampleSelect.disabled = true;
    return;
  }

  state.docxFiles.forEach((file, index) => {
    const option = document.createElement('option');
    option.value = String(index);
    option.textContent = relativePath(file);
    option.title = relativePath(file);
    elements.sampleSelect.appendChild(option);
  });
  elements.sampleSelect.disabled = false;
  const selectedIndex = state.docxFiles.indexOf(state.sampleFile);
  elements.sampleSelect.value = String(Math.max(0, selectedIndex));
}

const ENGINE_KEY = 'signature-tool:pdf-engine';
const ENGINE_NAMES = { libreoffice: 'LibreOffice', msoffice: 'Microsoft Office' };
const engineName = () => ENGINE_NAMES[state.engineId];

/** Умеет ли выбранный конвертер создавать PDF; kind — 'word' или 'powerPoint'. */
function canCreatePdf(kind, engineId = state.engineId) {
  return Boolean(state.engines[engineId]?.[kind]);
}

function updateKeepDocxOption() {
  const pdfReady = canCreatePdf('word') && !state.capabilitiesLoading;
  const canDisable = pdfReady && elements.wordPdfOption.checked && !state.processing;
  if ((!canCreatePdf('word') || !elements.wordPdfOption.checked) && !elements.keepDocxOption.checked) {
    // Без копии Word и без PDF результата бы не было — возвращаем копию Word.
    elements.keepDocxOption.checked = true;
  }
  elements.keepDocxOption.disabled = !canDisable;
  elements.keepDocxNote.textContent = canDisable
    ? 'Можно отключить — результатом будет только PDF'
    : canCreatePdf('word') ? 'Чтобы отключить, включите PDF для Word' : 'Нужен доступный PDF-экспорт';
}

function updatePdfOptions() {
  const local = isLocalAppOrigin();
  const name = engineName();
  const busy = state.processing || state.capabilitiesLoading;
  const word = canCreatePdf('word');
  const powerPoint = canCreatePdf('powerPoint');
  for (const input of elements.engineInputs) {
    input.checked = input.value === state.engineId;
    // Недоступный конвертер можно выбрать: ниже появится причина и кнопка «Проверить снова».
    input.disabled = busy || (input.value === 'msoffice' && !local);
  }
  elements.engineNote.textContent = state.engineId === 'msoffice'
    ? 'Через установленные Word и PowerPoint. Пока идёт обработка, не открывайте другие презентации.'
    : 'Если презентации не успевают преобразоваться, выберите Microsoft Office.';
  elements.wordPdfOption.disabled = !word || busy;
  elements.powerPointPdfOption.disabled = !powerPoint || busy;
  elements.libreOfficeNotice.hidden = word && powerPoint;
  elements.wordPdfNote.textContent = word ? `Через ${name}, пакетами до ${MAX_PDF_BATCH_FILES} файлов` : 'PDF-экспорт недоступен';
  elements.powerPointPdfNote.textContent = powerPoint ? `Через ${name}; оригинал не меняется` : 'PDF-экспорт недоступен';
  elements.wordPdfOption.title = word ? 'Создать PDF-копию обработанного DOCX' : `Проверьте ${name} на компьютере, где запущено приложение`;
  elements.powerPointPdfOption.title = powerPoint ? 'Создать PDF-копию исходной презентации' : `Проверьте ${name} на компьютере, где запущено приложение`;
  elements.libreOfficeNoticeText.textContent = state.capabilitiesLoading
    ? 'Проверяем LibreOffice и Microsoft Office на компьютере, где запущено приложение…'
    : !local
      ? 'Открыто удалённое превью: сервер не видит программы на вашем компьютере. Запустите Start.bat локально.'
      : state.engineError || state.engines[state.engineId]?.hint || `${name} не обнаружен. Если он установлен, нажмите «Проверить снова».`;
  elements.refreshPdfButton.disabled = state.capabilitiesLoading;
  elements.refreshPdfButton.textContent = state.capabilitiesLoading ? 'Проверяем…' : 'Проверить снова';
  updateKeepDocxOption();
  updateDirectSaveOption();
  updateProcessButton();
}

function savedEngineId() {
  try {
    const id = localStorage.getItem(ENGINE_KEY);
    return Object.hasOwn(ENGINE_NAMES, id ?? '') ? id : '';
  } catch {
    return '';
  }
}

/** Если пользователь ещё не выбирал конвертер, берём тот, что есть на компьютере. */
function chooseDefaultEngine() {
  const saved = savedEngineId();
  if (saved && (saved !== 'msoffice' || isLocalAppOrigin())) return saved;
  const usable = (id) => canCreatePdf('word', id) || canCreatePdf('powerPoint', id);
  return !usable('libreoffice') && usable('msoffice') && isLocalAppOrigin() ? 'msoffice' : 'libreoffice';
}

function selectEngine(id) {
  state.engineId = id;
  try {
    localStorage.setItem(ENGINE_KEY, id);
  } catch {
    // Хранилище может быть отключено: выбор просто не запомнится.
  }
  invalidateResults();
  updatePdfOptions();
  // Точный просмотр должен показывать то, что даст выбранный конвертер.
  if (isLocalAppOrigin() && state.sampleFile && (canCreatePdf('word') || state.previewMode === 'pdf')) void loadPreview(state.sampleFile);
}

async function loadCapabilities({ refresh = false } = {}) {
  if (state.capabilitiesLoading) return;
  const previousPdfSupport = canCreatePdf('word');
  state.capabilitiesLoading = true;
  state.engineError = '';
  updatePdfOptions();
  try {
    const endpoint = refresh ? '/api/capabilities?refresh=1' : '/api/capabilities';
    const response = await fetch(endpoint, { cache: 'no-store' });
    if (!response.ok) throw new Error('PDF API недоступен');
    state.engines = (await response.json()).engines ?? {};
  } catch (error) {
    state.engines = {};
    state.engineError = `Не удалось проверить PDF API: ${error.message || 'сервер приложения недоступен.'}`;
  } finally {
    state.engineId = chooseDefaultEngine();
    state.capabilitiesLoading = false;
    updatePdfOptions();
  }
  if (!previousPdfSupport && canCreatePdf('word') && isLocalAppOrigin() && state.sampleFile && state.previewMode === 'docx') {
    void loadPreview(state.sampleFile);
  }
}

function updateProcessButton() {
  const hasWordFiles = state.docxFiles.length > 0;
  const keepDocx = elements.keepDocxOption.checked;
  const canMakeWordPdf = hasWordFiles && elements.wordPdfOption.checked && canCreatePdf('word');
  const canMakePowerPointPdf = state.powerPointFiles.length > 0 && elements.powerPointPdfOption.checked && canCreatePdf('powerPoint');
  const hasWordPlacement = state.placements.length > 0 && state.assets.length > 0 && state.sampleFile && state.wordAnalysis
    && state.placements.every((placement) => placement.cellAnchor || placement.pageIndex < state.wordAnalysis.pageCount);
  const canProcess = hasWordFiles ? Boolean(hasWordPlacement && (keepDocx || canMakeWordPdf)) : canMakePowerPointPdf;
  elements.processButton.disabled = state.processing || !canProcess;

  if (state.processing) {
    elements.processButtonText.textContent = 'Обработка…';
    elements.processButtonArrow.hidden = true;
    elements.processSpinner.hidden = false;
    elements.runHint.textContent = elements.directSaveOption.checked
      ? 'Подождите, пока файлы будут обработаны и записаны в выбранную папку.'
      : 'Подождите, пока документы будут обработаны и собраны в архив.';
    return;
  }
  elements.processButtonText.textContent = state.lastZipBlob && !state.lastResult?.directSave ? 'Собрать результат ещё раз' : 'Обработать документы';
  elements.processButtonArrow.hidden = false;
  elements.processSpinner.hidden = true;

  if (state.lastResult) {
    if (state.lastResult.stopped) {
      elements.runHint.textContent = `Обработка остановлена; сохранено файлов: ${state.lastResult.outputCount || 0}.${state.lastResult.rescueHint ? ` ${state.lastResult.rescueHint}` : ''}`;
    } else if (state.lastResult.rescueHint) {
      elements.runHint.textContent = `${state.lastResult.rescueHint} Оригиналы не изменялись.`;
    } else if (state.lastResult.errorMessage) {
      elements.runHint.textContent = state.lastResult.errorMessage;
    } else if (state.lastResult.outputCount > 0) {
      elements.runHint.textContent = state.lastResult.directSave
        ? `Результаты сохранены в «${state.lastResult.outputFolderName}»; оригиналы не изменялись.`
        : `Архив «${state.lastZipName || 'результата'}» готов; оригиналы не изменялись.`;
    } else {
      elements.runHint.textContent = 'Не удалось создать результат. Проверьте сообщения выше.';
    }
    return;
  }

  if (hasWordFiles && !state.assets.length) {
    elements.runHint.textContent = 'Добавьте PNG или JPG, затем перетащите изображение на образец.';
  } else if (hasWordFiles && !state.placements.length) {
    elements.runHint.textContent = 'Разместите хотя бы одно изображение на странице образца.';
  } else if (hasWordFiles && state.placements.some((placement) => !placement.cellAnchor && placement.pageIndex >= (state.wordAnalysis?.pageCount || 1))) {
    elements.runHint.textContent = 'На выбранной странице нет сохранённого якоря в DOCX. Перейдите на доступную страницу или укажите ячейку таблицы.';
  } else if (hasWordFiles) {
    const pdfEnabled = elements.wordPdfOption.checked && canCreatePdf('word');
    elements.runHint.textContent = !keepDocx && pdfEnabled
      ? `Будут созданы только PDF-копии: ${state.docxFiles.length}.`
      : `Будет создано копий DOCX: ${state.docxFiles.length}${pdfEnabled ? ' и PDF' : ''}.`;
  } else if (canMakePowerPointPdf) {
    elements.runHint.textContent = `Будут созданы PDF-копии презентаций: ${state.powerPointFiles.length}.`;
  } else if (state.powerPointFiles.length && !canCreatePdf('powerPoint')) {
    elements.runHint.textContent = 'Для создания PDF-копий PowerPoint нужен LibreOffice или Microsoft PowerPoint.';
  } else if (state.folderSelected) {
    elements.runHint.textContent = 'В выбранной папке нет DOCX или PowerPoint для обработки.';
  } else {
    elements.runHint.textContent = 'Выберите папку, изображение и укажите его положение на образце.';
  }
}

function renderAssets() {
  elements.assetList.replaceChildren();
  if (state.assets.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'asset-empty';
    empty.innerHTML = '<div class="asset-empty-icon" aria-hidden="true"><svg viewBox="0 0 24 24"><rect x="4" y="4" width="16" height="16" rx="3"/><circle cx="9" cy="9" r="1.5"/><path d="m5.5 17 4.4-4.4 2.7 2.7 2.8-3.2 3.1 3.7"/></svg></div><span>Пока нет изображений</span><small>Добавьте файл, затем перетащите его на лист</small>';
    elements.assetList.appendChild(empty);
  } else {
    for (const asset of state.assets) {
      const card = document.createElement('div');
      card.className = `asset-card${asset.id === state.activeAssetId ? ' active' : ''}`;
      card.draggable = true;
      card.tabIndex = 0;
      card.setAttribute('role', 'button');
      card.setAttribute('aria-label', `${asset.name}. Перетащите на лист, чтобы разместить.`);
      card.title = 'Перетащите изображение на лист или нажмите, чтобы выбрать';
      card.addEventListener('click', () => selectAsset(asset.id));
      card.addEventListener('keydown', (event) => {
        if (event.key === 'Enter' || event.key === ' ') {
          event.preventDefault();
          selectAsset(asset.id);
        }
      });
      card.addEventListener('dragstart', (event) => {
        event.dataTransfer?.setData('application/x-docx-sign-asset', asset.id);
        event.dataTransfer?.setData('text/plain', asset.id);
        if (event.dataTransfer) event.dataTransfer.effectAllowed = 'copy';
        card.classList.add('dragging');
      });
      card.addEventListener('dragend', () => card.classList.remove('dragging'));

      const thumbWrap = document.createElement('div');
      thumbWrap.className = 'asset-thumb-wrap';
      const image = document.createElement('img');
      image.src = asset.url;
      image.alt = '';
      thumbWrap.appendChild(image);
      const info = document.createElement('div');
      info.className = 'asset-info';
      const name = document.createElement('strong');
      name.textContent = asset.name;
      name.title = asset.name;
      const details = document.createElement('small');
      details.textContent = `${asset.width} × ${asset.height} px · ${formatBytes(asset.file.size)}`;
      info.append(name, details);
      const active = document.createElement('span');
      active.className = 'asset-active-indicator';
      active.textContent = '✓';
      const remove = document.createElement('button');
      remove.className = 'asset-remove';
      remove.type = 'button';
      remove.setAttribute('aria-label', `Удалить ${asset.name}`);
      remove.textContent = '×';
      remove.addEventListener('click', (event) => {
        event.stopPropagation();
        removeAsset(asset.id);
      });
      card.append(thumbWrap, info, active, remove);
      elements.assetList.appendChild(card);
    }
  }

  const active = state.assets.find((asset) => asset.id === state.activeAssetId);
  elements.activeAssetHint.hidden = !active;
  elements.activeAssetName.textContent = active?.name || '';
  elements.placeImageButton.disabled = state.processing || !active || !state.sampleFile || !state.wordAnalysis || !canPlaceAtCurrentTarget();
  updateProcessButton();
}

function selectAsset(assetId) {
  state.activeAssetId = assetId;
  renderAssets();
  renderPlacementOverlays();
}

function removeAsset(assetId) {
  const asset = state.assets.find((candidate) => candidate.id === assetId);
  if (asset) URL.revokeObjectURL(asset.url);
  state.assets = state.assets.filter((candidate) => candidate.id !== assetId);
  state.placements = state.placements.filter((placement) => placement.assetId !== assetId);
  if (state.activeAssetId === assetId) state.activeAssetId = state.assets[0]?.id || null;
  if (state.selectedPlacementId && !state.placements.some((placement) => placement.id === state.selectedPlacementId)) state.selectedPlacementId = null;
  invalidateResults();
  renderAssets();
  renderPlacementOverlays();
  updatePlacementTools();
}

async function imageDimensions(file, url) {
  const image = new Image();
  image.decoding = 'async';
  image.src = url;
  await image.decode();
  if (!image.naturalWidth || !image.naturalHeight) throw new Error('Не удалось определить размер изображения.');
  return { width: image.naturalWidth, height: image.naturalHeight, aspectRatio: image.naturalWidth / image.naturalHeight };
}

async function addImages(files) {
  const additions = [];
  const errors = [];
  for (const file of files) {
    const extension = getSupportedImageExtension(file);
    if (!extension) {
      errors.push(`${file.name}: нужен PNG или JPG`);
      continue;
    }
    const url = URL.createObjectURL(file);
    try {
      const dimensions = await imageDimensions(file, url);
      additions.push({
        id: crypto.randomUUID(),
        file,
        name: file.name,
        extension,
        url,
        ...dimensions,
      });
    } catch (error) {
      URL.revokeObjectURL(url);
      errors.push(`${file.name}: ${error.message}`);
    }
  }
  state.assets.push(...additions);
  if (additions.length) invalidateResults();
  if (!state.activeAssetId && additions.length) state.activeAssetId = additions[0].id;
  renderAssets();
  if (errors.length) showToast(errors.slice(0, 2).join(' · '), 'error');
  else if (additions.length) showToast(`Добавлено изображений: ${additions.length}`);
}

function getSelectedPlacement() {
  return state.placements.find((placement) => placement.id === state.selectedPlacementId) || null;
}

function getAsset(assetId) {
  return state.assets.find((asset) => asset.id === assetId) || null;
}

function pageElementForCurrentPage() {
  if (state.previewMode === 'pdf') return state.pdfPaper;
  return state.docxPages[state.pageIndex] || null;
}

function canPlaceOnCurrentPage() {
  return Boolean(state.wordAnalysis && state.pageIndex < state.wordAnalysis.pageCount);
}

function canPlaceAtCurrentTarget() {
  return Boolean(state.wordAnalysis && (state.selectedCellAnchor || canPlaceOnCurrentPage()));
}

function cellAnchorKey(anchor) {
  return `${anchor.tableIndex}:${anchor.rowIndex}:${anchor.cellIndex}`;
}

function refreshCellAnchorClasses() {
  const mount = elements.docxPreviewMount;
  mount.classList.toggle('cell-anchor-mode', state.cellSelectionMode);
  for (const cell of mount.querySelectorAll('.cell-anchor-target')) {
    const matches = state.selectedCellAnchor
      && cell.dataset.cellAnchorKey === cellAnchorKey(state.selectedCellAnchor);
    cell.classList.toggle('cell-anchor-selected', Boolean(matches));
  }
}

function updateTableAnchorControls() {
  const hasTables = Boolean(state.sampleFile && state.wordAnalysis?.tables?.length);
  elements.tableAnchorControls.hidden = !hasTables;
  if (!hasTables) return;

  elements.tableAnchorButton.disabled = state.processing || state.previewLoading || Boolean(state.tableTargetMappingError);
  elements.tableAnchorButton.setAttribute('aria-pressed', String(state.cellSelectionMode));
  elements.tableAnchorButton.textContent = state.cellSelectionMode
    ? 'Отменить выбор'
    : state.selectedCellAnchor ? 'Выбрать другую' : 'Выбрать ячейку';
  elements.tableAnchorButton.title = state.previewMode === 'pdf'
    ? 'Откроется структурный предпросмотр DOCX, в котором можно выбрать ячейку, даже если её границы не видны.'
    : 'Подсветить и выбрать целевую ячейку таблицы.';

  const status = state.tableTargetMappingError
    ? state.tableTargetMappingError
    : state.cellSelectionMode
      ? 'Нажмите нужную ячейку на листе'
      : state.selectedCellAnchor
        ? `Таблица ${state.selectedCellAnchor.tableIndex + 1} · строка ${state.selectedCellAnchor.rowIndex + 1} · ячейка ${state.selectedCellAnchor.cellIndex + 1}`
        : '';
  elements.tableAnchorStatus.hidden = !status;
  elements.tableAnchorStatus.textContent = status;
  elements.tableAnchorStatus.dataset.error = String(Boolean(state.tableTargetMappingError));
  elements.clearTableAnchorButton.hidden = !state.selectedCellAnchor;
  elements.clearTableAnchorButton.disabled = state.processing;
  elements.restorePdfPreviewButton.hidden = !(state.pdfDocument && state.previewMode === 'docx');
  elements.restorePdfPreviewButton.disabled = state.processing || state.previewLoading;
  refreshCellAnchorClasses();
}

function mapPreviewTableCells() {
  state.tableTargetMappingError = null;
  for (const cell of elements.docxPreviewMount.querySelectorAll('.cell-anchor-target')) {
    cell.classList.remove('cell-anchor-target', 'cell-anchor-selected');
    delete cell.dataset.cellAnchorKey;
  }

  const sourceTables = state.wordAnalysis?.tables || [];
  if (!sourceTables.length) {
    updateTableAnchorControls();
    return;
  }
  const previewTables = state.docxPages.flatMap((page) => Array.from(page.querySelectorAll('article table')));
  if (previewTables.length !== sourceTables.length) {
    state.tableTargetMappingError = 'Не удалось сопоставить таблицы предпросмотра с DOCX.';
    updateTableAnchorControls();
    return;
  }

  for (let tableIndex = 0; tableIndex < sourceTables.length; tableIndex += 1) {
    const sourceTable = sourceTables[tableIndex];
    const previewTable = previewTables[tableIndex];
    const previewRows = Array.from(previewTable.rows);
    if (previewRows.length !== sourceTable.rows.length) {
      state.tableTargetMappingError = 'Не удалось точно сопоставить строки таблицы с DOCX.';
      break;
    }

    for (let rowIndex = 0; rowIndex < sourceTable.rows.length; rowIndex += 1) {
      const sourceRow = sourceTable.rows[rowIndex];
      const previewCells = Array.from(previewRows[rowIndex].cells);
      const leadingPlaceholder = sourceRow.gridBefore > 0 ? 1 : 0;
      const trailingPlaceholder = sourceRow.gridAfter > 0 ? 1 : 0;
      if (previewCells.length !== sourceRow.cells.length + leadingPlaceholder + trailingPlaceholder) {
        state.tableTargetMappingError = 'В этой таблице есть объединённые или пропущенные ячейки, которые предпросмотр не смог сопоставить.';
        break;
      }

      sourceRow.cells.forEach((sourceCell, cellIndex) => {
        const target = previewCells[leadingPlaceholder + cellIndex];
        if (!target || target.style.display === 'none') return;
        target.classList.add('cell-anchor-target');
        target.dataset.cellAnchorKey = `${tableIndex}:${rowIndex}:${cellIndex}`;
        target.addEventListener('click', (event) => {
          if (!state.cellSelectionMode || state.processing) return;
          event.preventDefault();
          event.stopPropagation();
          chooseTableCell({ tableIndex, rowIndex, cellIndex, sourceCell }, target, state.docxPages.find((page) => page.contains(target)));
        });
      });
      if (state.tableTargetMappingError) break;
    }
    if (state.tableTargetMappingError) break;
  }

  if (state.tableTargetMappingError) {
    for (const cell of elements.docxPreviewMount.querySelectorAll('.cell-anchor-target')) {
      cell.classList.remove('cell-anchor-target', 'cell-anchor-selected');
      delete cell.dataset.cellAnchorKey;
    }
  }
  updateTableAnchorControls();
}

function chooseTableCell(target, cellElement, pageElement) {
  const cellRect = cellElement.getBoundingClientRect();
  const pageRect = pageElement?.getBoundingClientRect();
  if (!cellRect.width || !cellRect.height || !pageRect?.width || !pageRect.height) return;
  const analysis = state.wordAnalysis;
  const sourceParagraph = Array.from(target.sourceCell.getElementsByTagNameNS(analysis.wordNs, 'p')).find((candidate) => {
    let parent = candidate.parentNode;
    while (parent && parent !== target.sourceCell && !(parent.namespaceURI === analysis.wordNs && parent.localName === 'tc')) parent = parent.parentNode;
    return parent === target.sourceCell;
  });
  const paragraphIndex = sourceParagraph ? analysis.paragraphs.indexOf(sourceParagraph) : -1;
  const section = paragraphIndex >= 0 ? analysis.sectionPerParagraph[paragraphIndex] : null;
  const pageSizeNode = Array.from(section?.childNodes || []).find((node) => node.nodeType === 1 && node.namespaceURI === analysis.wordNs && node.localName === 'pgSz');
  const fallbackPageSize = analysis.pages[state.docxPages.indexOf(pageElement)]?.size || analysis.pages[0]?.size || { width: 11906, height: 16838 };
  const pageWidth = Number(pageSizeNode?.getAttributeNS(analysis.wordNs, 'w') || pageSizeNode?.getAttribute('w:w') || pageSizeNode?.getAttribute('w'));
  const pageHeight = Number(pageSizeNode?.getAttributeNS(analysis.wordNs, 'h') || pageSizeNode?.getAttribute('w:h') || pageSizeNode?.getAttribute('h'));
  const pageSize = {
    width: Number.isFinite(pageWidth) && pageWidth > 0 ? pageWidth : fallbackPageSize.width,
    height: Number.isFinite(pageHeight) && pageHeight > 0 ? pageHeight : fallbackPageSize.height,
  };
  const paragraphPreview = Array.from(cellElement.querySelectorAll('p')).find((candidate) => candidate.closest('td, th') === cellElement);
  const paragraphRect = paragraphPreview?.getBoundingClientRect() || cellRect;
  const x = Math.max(0, Math.min(0.98, (cellRect.left + cellRect.width / 2 - pageRect.left) / pageRect.width));
  const y = Math.max(0, Math.min(0.98, (cellRect.top + cellRect.height / 2 - pageRect.top) / pageRect.height));

  state.selectedCellAnchor = {
    tableIndex: target.tableIndex,
    rowIndex: target.rowIndex,
    cellIndex: target.cellIndex,
    pageIndex: state.docxPages.indexOf(pageElement),
    samplePageSize: { width: pageSize.width, height: pageSize.height },
    paragraphLeftX: (paragraphRect.left - pageRect.left) / pageRect.width,
    paragraphTopY: (paragraphRect.top - pageRect.top) / pageRect.height,
    defaultX: x,
    defaultY: y,
    cellWidthRatio: cellRect.width / pageRect.width,
  };
  state.cellSelectionMode = false;
  state.selectedPlacementId = null;
  invalidateResults();
  refreshCellAnchorClasses();
  renderPlacementOverlays();
  updatePlacementTools();
  showToast('Ячейка выбрана. Теперь нажмите «Вставить в ячейку».');
}

function clearTableAnchor() {
  state.cellSelectionMode = false;
  state.selectedCellAnchor = null;
  refreshCellAnchorClasses();
  updatePlacementTools();
}

function getPageDimensions(element) {
  const rect = element?.getBoundingClientRect();
  if (!rect || !rect.width || !rect.height) return { width: 0, height: 0 };
  return { width: rect.width, height: rect.height };
}

function normalizedImageHeight(placement, asset, pageDimensions) {
  if (!asset || !pageDimensions.width || !pageDimensions.height || !asset.aspectRatio) return 0;
  return placement.width * pageDimensions.width / pageDimensions.height / asset.aspectRatio;
}

function clampPlacement(placement, asset, pageDimensions) {
  placement.width = Math.max(0.08, Math.min(0.48, placement.width));
  placement.x = Math.max(0, Math.min(1 - placement.width, placement.x));
  const height = normalizedImageHeight(placement, asset, pageDimensions);
  placement.y = Math.max(0, Math.min(Math.max(0, 1 - height), placement.y));
}

function refreshSelectionClasses() {
  const layer = pageElementForCurrentPage()?.querySelector('.signature-layer');
  if (!layer) return;
  for (const item of layer.querySelectorAll('.signature-placement')) {
    item.classList.toggle('is-selected', item.dataset.placementId === state.selectedPlacementId);
  }
}

function updatePlacementTools() {
  const placement = getSelectedPlacement();
  const onCurrentPage = placement?.pageIndex === state.pageIndex;
  elements.placementTools.hidden = !onCurrentPage;
  elements.placementGuidance.hidden = Boolean(onCurrentPage);
  elements.placeImageButtonText.textContent = state.selectedCellAnchor ? 'Вставить в ячейку' : 'Вставить на страницу';
  if (onCurrentPage) {
    const percent = Math.round(placement.width * 100);
    elements.placementWidth.value = String(percent);
    elements.placementWidthLabel.textContent = `${percent}%`;
    const asset = getAsset(placement.assetId);
    elements.guidanceText.textContent = asset ? `Перетаскивайте изображение за центр; размер меняется за нижний правый угол.` : 'Выберите изображение и перетащите его на лист.';
  } else if (!state.sampleFile) {
    elements.guidanceText.textContent = 'Изображение можно перетащить из списка слева прямо на страницу.';
  } else if (!state.assets.length) {
    elements.guidanceText.textContent = 'Добавьте PNG или JPG слева, затем перетащите его на лист.';
  } else if (!canPlaceOnCurrentPage()) {
    elements.guidanceText.textContent = 'На этой странице DOCX не хранит точку привязки. Выберите страницу с сохранённым разрывом.';
  } else {
    elements.guidanceText.textContent = 'Изображение можно перетащить из списка слева прямо на страницу.';
  }
  const count = state.placements.length;
  elements.placementCount.innerHTML = `<strong>${count}</strong> ${count === 1 ? 'размещение' : count > 1 && count < 5 ? 'размещения' : 'размещений'}`;
  refreshSelectionClasses();
  updateTableAnchorControls();
  updateProcessButton();
}

function updatePlacementElement(element, placement, pageRect) {
  const asset = getAsset(placement.assetId);
  clampPlacement(placement, asset, pageRect);
  element.style.left = `${placement.x * 100}%`;
  element.style.top = `${placement.y * 100}%`;
  element.style.width = `${placement.width * 100}%`;
}

function removePlacement(placementId) {
  state.placements = state.placements.filter((placement) => placement.id !== placementId);
  if (state.selectedPlacementId === placementId) state.selectedPlacementId = null;
  invalidateResults();
  renderPlacementOverlays();
  updatePlacementTools();
}

function attachPlacementInteractions(element, placement, pageElement) {
  element.addEventListener('pointerdown', (event) => {
    if (event.target.closest('.placement-remove')) return;
    event.preventDefault();
    event.stopPropagation();
    const resize = Boolean(event.target.closest('.resize-handle'));
    state.selectedPlacementId = placement.id;
    refreshSelectionClasses();
    updatePlacementTools();
    const rect = pageElement.getBoundingClientRect();
    const startX = event.clientX;
    const startY = event.clientY;
    const startLeft = placement.x;
    const startTop = placement.y;
    const startWidth = placement.width;
    const mode = resize ? 'resize' : 'move';
    let invalidated = false;
    element.setPointerCapture?.(event.pointerId);

    const onMove = (moveEvent) => {
      if (!invalidated) {
        invalidateResults();
        invalidated = true;
      }
      if (mode === 'move') {
        placement.x = startLeft + (moveEvent.clientX - startX) / rect.width;
        placement.y = startTop + (moveEvent.clientY - startY) / rect.height;
      } else {
        placement.width = startWidth + (moveEvent.clientX - startX) / rect.width;
      }
      updatePlacementElement(element, placement, rect);
      const percent = Math.round(placement.width * 100);
      elements.placementWidth.value = String(percent);
      elements.placementWidthLabel.textContent = `${percent}%`;
      updateProcessButton();
    };
    const finish = () => {
      element.removeEventListener('pointermove', onMove);
      element.removeEventListener('pointerup', finish);
      element.removeEventListener('pointercancel', finish);
      element.releasePointerCapture?.(event.pointerId);
      updatePlacementTools();
    };
    element.addEventListener('pointermove', onMove);
    element.addEventListener('pointerup', finish, { once: true });
    element.addEventListener('pointercancel', finish, { once: true });
  });

  element.addEventListener('click', (event) => {
    if (event.target.closest('.placement-remove')) return;
    event.stopPropagation();
    state.selectedPlacementId = placement.id;
    refreshSelectionClasses();
    updatePlacementTools();
  });
}

function renderPlacementOverlays() {
  const pageElement = pageElementForCurrentPage();
  if (!pageElement || elements.previewHost.hidden) return;
  pageElement.querySelector('.signature-layer')?.remove();
  const pageRect = getPageDimensions(pageElement);
  const layer = document.createElement('div');
  layer.className = 'signature-layer';
  layer.setAttribute('aria-label', 'Слой размещённых изображений');
  const current = state.placements.filter((placement) => placement.pageIndex === state.pageIndex);

  for (const placement of current) {
    const asset = getAsset(placement.assetId);
    if (!asset) continue;
    const item = document.createElement('div');
    item.className = `signature-placement${placement.id === state.selectedPlacementId ? ' is-selected' : ''}`;
    item.dataset.placementId = placement.id;
    item.tabIndex = 0;
    item.setAttribute('role', 'button');
    item.setAttribute('aria-label', `${asset.name}, размещение ${Math.round(placement.x * 100)} процентов слева и ${Math.round(placement.y * 100)} процентов сверху`);
    updatePlacementElement(item, placement, pageRect);

    const image = document.createElement('img');
    image.src = asset.url;
    image.alt = asset.name;
    image.draggable = false;
    item.appendChild(image);

    const remove = document.createElement('button');
    remove.className = 'placement-remove';
    remove.type = 'button';
    remove.setAttribute('aria-label', `Удалить размещение ${asset.name}`);
    remove.innerHTML = '<svg viewBox="0 0 12 12" aria-hidden="true"><path d="m3 3 6 6m0-6L3 9"/></svg>';
    remove.addEventListener('pointerdown', (event) => event.stopPropagation());
    remove.addEventListener('click', (event) => {
      event.stopPropagation();
      removePlacement(placement.id);
    });
    item.appendChild(remove);

    const resize = document.createElement('span');
    resize.className = 'resize-handle';
    resize.setAttribute('aria-label', 'Изменить размер');
    item.appendChild(resize);
    attachPlacementInteractions(item, placement, pageElement);
    layer.appendChild(item);
  }

  pageElement.appendChild(layer);
  pageElement.onclick = (event) => {
    if (!event.target.closest?.('.signature-placement')) {
      state.selectedPlacementId = null;
      updatePlacementTools();
    }
  };
  updatePlacementTools();
}

function addPlacement(assetId, coordinates = null) {
  const asset = getAsset(assetId);
  if (!asset || !state.sampleFile) return;
  const cellAnchor = !coordinates && state.selectedCellAnchor ? { ...state.selectedCellAnchor } : null;
  const targetPageIndex = cellAnchor?.pageIndex ?? state.pageIndex;
  if (cellAnchor && targetPageIndex !== state.pageIndex) {
    state.pageIndex = targetPageIndex;
    state.docxPages.forEach((page, index) => { page.hidden = index !== targetPageIndex; });
    updatePreviewControls();
  }
  const pageElement = pageElementForCurrentPage();
  if (!pageElement) return;
  if (!cellAnchor && !canPlaceOnCurrentPage()) {
    showToast('В DOCX нет сохранённой точки привязки для этой страницы. Выберите страницу с разрывом или укажите ячейку таблицы.', 'error');
    return;
  }
  const pageDimensions = getPageDimensions(pageElement);
  let width = 0.24;
  const maxWidthForTallImage = 0.16 * asset.aspectRatio * (pageDimensions.height / Math.max(1, pageDimensions.width));
  width = Math.max(0.08, Math.min(width, maxWidthForTallImage));
  if (cellAnchor?.cellWidthRatio) width = Math.min(width, Math.max(0.08, cellAnchor.cellWidthRatio * 0.82));
  const imageHeight = width * pageDimensions.width / Math.max(1, pageDimensions.height) / asset.aspectRatio;
  const placement = {
    id: crypto.randomUUID(),
    assetId,
    pageIndex: targetPageIndex,
    x: cellAnchor
      ? cellAnchor.defaultX - width / 2
      : coordinates?.center ? coordinates.x - width / 2 : coordinates?.x ?? 0.68,
    y: cellAnchor
      ? cellAnchor.defaultY - imageHeight / 2
      : coordinates?.center ? coordinates.y - imageHeight / 2 : coordinates?.y ?? 0.74,
    width,
    ...(cellAnchor ? { cellAnchor } : {}),
  };
  clampPlacement(placement, asset, pageDimensions);
  invalidateResults();
  state.placements.push(placement);
  state.selectedPlacementId = placement.id;
  renderPlacementOverlays();
  updatePlacementTools();
}

function handleDrop(pageElement, event, pageIndex) {
  event.preventDefault();
  pageElement.classList.remove('page-drop-active');
  const assetId = event.dataTransfer?.getData('application/x-docx-sign-asset') || event.dataTransfer?.getData('text/plain');
  if (!assetId) return;
  const asset = getAsset(assetId);
  if (!asset) return;
  const rect = pageElement.getBoundingClientRect();
  const width = Math.min(1, Math.max(0, (event.clientX - rect.left) / rect.width));
  const height = Math.min(1, Math.max(0, (event.clientY - rect.top) / rect.height));
  state.pageIndex = pageIndex;
  if (state.previewMode === 'docx') {
    state.docxPages.forEach((page, index) => { page.hidden = index !== pageIndex; });
  }
  updatePreviewControls();
  renderPlacementOverlays();
  addPlacement(assetId, { x: width, y: height, center: true });
}

function attachDropHandlers(pageElement, pageIndex) {
  pageElement.addEventListener('dragover', (event) => {
    event.preventDefault();
    if (event.dataTransfer) event.dataTransfer.dropEffect = 'copy';
    pageElement.classList.add('page-drop-active');
  });
  pageElement.addEventListener('dragleave', (event) => {
    if (!pageElement.contains(event.relatedTarget)) pageElement.classList.remove('page-drop-active');
  });
  pageElement.addEventListener('drop', (event) => handleDrop(pageElement, event, pageIndex));
  pageElement.addEventListener('dblclick', (event) => {
    if (!state.activeAssetId || event.target.closest('.signature-placement')) return;
    if (state.cellSelectionMode || (state.selectedCellAnchor?.pageIndex === pageIndex && event.target.closest('.cell-anchor-target'))) return;
    const rect = pageElement.getBoundingClientRect();
    const x = (event.clientX - rect.left) / rect.width;
    const y = (event.clientY - rect.top) / rect.height;
    addPlacement(state.activeAssetId, { x, y, center: true });
  });
}

function updatePreviewControls() {
  const count = Math.max(1, state.previewPageCount || 1);
  const page = Math.min(state.pageIndex + 1, count);
  elements.pageControl.hidden = !state.sampleFile || count <= 1;
  elements.currentPageNumber.textContent = String(page);
  elements.totalPageNumber.textContent = String(count);
  elements.previousPageButton.disabled = state.processing || state.pageIndex <= 0;
  elements.nextPageButton.disabled = state.processing || state.pageIndex >= count - 1;
  elements.zoomOutButton.disabled = state.processing || state.zoom <= 0.55;
  elements.zoomInButton.disabled = state.processing || state.zoom >= 1.3;
  elements.zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;
  elements.placeImageButton.disabled = state.processing || !state.activeAssetId || !state.sampleFile || !canPlaceAtCurrentTarget();
}

function setPreviewStatus(text, approximate = false) {
  elements.previewStatus.hidden = !text;
  elements.previewStatus.classList.toggle('approximate', approximate);
  elements.previewStatusText.textContent = text || '';
}

function setSampleFile(file) {
  state.sampleFile = file;
  state.pageIndex = 0;
  state.docxPages = [];
  state.pdfDocument = null;
  state.pdfPaper = null;
  state.wordAnalysis = null;
  state.previewMode = null;
  state.previewPageCount = 1;
  state.selectedPlacementId = null;
  state.cellSelectionMode = false;
  state.selectedCellAnchor = null;
  state.tableTargetMappingError = null;
  elements.docxStyles.replaceChildren();
  elements.docxPreviewMount.replaceChildren();
  elements.pdfPreviewMount.replaceChildren();
  elements.sampleSelect.value = String(state.docxFiles.indexOf(file));
  updatePreviewControls();
  updatePlacementTools();
  updateProcessButton();
  if (file) void loadPreview(file);
}

async function getWordAnalysis(file) {
  const buffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buffer);
  const entry = zip.file('word/document.xml');
  if (!entry) throw new Error('В архиве не найден документ Word (word/document.xml).');
  const xml = new DOMParser().parseFromString(await entry.async('string'), 'application/xml');
  const parseError = xml.getElementsByTagName('parsererror')[0];
  if (parseError) throw new Error('Файл DOCX содержит повреждённый XML.');
  return { analysis: analyzeWordXml(xml), buffer };
}

async function convertToPdf(blobOrFile, filename, { signal } = {}) {
  const body = blobOrFile instanceof ArrayBuffer || blobOrFile instanceof Uint8Array
    ? blobOrFile
    : await blobOrFile.arrayBuffer();
  const response = await fetch(`/api/convert-to-pdf?engine=${state.engineId}&filename=${encodeURIComponent(filename)}`, {
    method: 'POST',
    headers: { 'content-type': 'application/octet-stream' },
    body,
    signal,
  });
  if (!response.ok) {
    const payload = await response.json().catch(() => ({}));
    throw new Error(payload.error || `Не удалось создать PDF (${response.status}).`);
  }
  return response.blob();
}

async function renderPdfDocument(pdfBlob, token) {
  const data = new Uint8Array(await pdfBlob.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  if (token !== state.renderToken) return false;
  state.pdfDocument = pdf;
  state.previewMode = 'pdf';
  state.previewPageCount = pdf.numPages;
  state.pageIndex = Math.min(state.pageIndex, pdf.numPages - 1);
  elements.docxPreviewMount.hidden = true;
  elements.pdfPreviewMount.hidden = false;
  elements.docxPreviewMount.replaceChildren();
  elements.docxStyles.replaceChildren();
  setPreviewStatus(`Точный просмотр · ${engineName()}`, false);
  await renderCurrentPdfPage(token);
  return true;
}

async function renderCurrentPdfPage(expectedToken = state.renderToken) {
  if (!state.pdfDocument || expectedToken !== state.renderToken) return;
  const pageNumber = Math.min(state.pageIndex + 1, state.pdfDocument.numPages);
  const page = await state.pdfDocument.getPage(pageNumber);
  if (expectedToken !== state.renderToken) return;
  const baseViewport = page.getViewport({ scale: 1 });
  const availableWidth = Math.max(280, elements.canvasArea.clientWidth - 80);
  const fitScale = Math.min(1.35, availableWidth / baseViewport.width);
  const displayScale = fitScale * state.zoom;
  const viewport = page.getViewport({ scale: displayScale });
  const pixelRatio = Math.min(window.devicePixelRatio || 1, 2);
  const paper = document.createElement('div');
  paper.className = 'pdf-paper';
  paper.style.width = `${viewport.width}px`;
  paper.style.height = `${viewport.height}px`;
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(viewport.width * pixelRatio);
  canvas.height = Math.round(viewport.height * pixelRatio);
  canvas.style.width = `${viewport.width}px`;
  canvas.style.height = `${viewport.height}px`;
  const context = canvas.getContext('2d', { alpha: false });
  context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
  paper.appendChild(canvas);
  elements.pdfPreviewMount.replaceChildren(paper);
  state.pdfPaper = paper;
  attachDropHandlers(paper, state.pageIndex);
  const layer = document.createElement('div');
  layer.className = 'signature-layer';
  paper.appendChild(layer);
  await page.render({ canvasContext: context, viewport }).promise;
  if (expectedToken !== state.renderToken) return;
  renderPlacementOverlays();
}

async function restorePdfPreview() {
  if (!state.pdfDocument) return;
  const token = state.renderToken;
  state.cellSelectionMode = false;
  state.previewMode = 'pdf';
  state.previewPageCount = state.pdfDocument.numPages;
  state.pageIndex = Math.min(state.pageIndex, state.previewPageCount - 1);
  elements.docxPreviewMount.hidden = true;
  elements.pdfPreviewMount.hidden = false;
  setPreviewStatus(`Точный просмотр · ${engineName()}`, false);
  updatePreviewControls();
  await renderCurrentPdfPage(token);
  updatePlacementTools();
}

async function renderDocxFallback(file, token) {
  const buffer = await file.arrayBuffer();
  if (token !== state.renderToken) return false;
  elements.pdfPreviewMount.hidden = true;
  elements.docxPreviewMount.hidden = false;
  elements.docxPreviewMount.replaceChildren();
  elements.docxStyles.replaceChildren();
  await renderAsync(buffer, elements.docxPreviewMount, elements.docxStyles, {
    breakPages: true,
    ignoreLastRenderedPageBreak: false,
    ignoreWidth: false,
    ignoreHeight: false,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
  });
  if (token !== state.renderToken) return false;
  state.previewMode = 'docx';
  state.docxPages = Array.from(elements.docxPreviewMount.querySelectorAll('section.docx'));
  state.previewPageCount = Math.max(1, state.docxPages.length);
  state.pageIndex = Math.min(state.pageIndex, state.previewPageCount - 1);
  state.docxPages.forEach((page, index) => {
    page.hidden = index !== state.pageIndex;
    attachDropHandlers(page, index);
  });
  elements.docxPreviewMount.style.zoom = String(state.zoom);
  mapPreviewTableCells();
  setPreviewStatus('Структурный просмотр · вёрстка может отличаться', true);
  updatePreviewControls();
  renderPlacementOverlays();
  return true;
}

async function loadPreview(file) {
  state.renderToken += 1;
  const token = state.renderToken;
  state.previewLoading = true;
  state.cellSelectionMode = false;
  state.tableTargetMappingError = null;
  state.previewMode = null;
  state.pdfDocument = null;
  state.pdfPaper = null;
  state.docxPages = [];
  setPreviewStatus('', false);
  elements.previewError.hidden = true;
  elements.previewLoading.hidden = false;
  elements.previewHost.hidden = true;
  elements.emptyState.hidden = true;
  elements.noDocxState.hidden = true;
  elements.docxPreviewMount.replaceChildren();
  elements.pdfPreviewMount.replaceChildren();
  elements.docxStyles.replaceChildren();
  elements.docxPreviewMount.hidden = true;
  elements.pdfPreviewMount.hidden = true;
  elements.sampleSelect.title = relativePath(file);
  try {
    const { analysis, buffer } = await getWordAnalysis(file);
    if (token !== state.renderToken) return;
    state.wordAnalysis = analysis;
    state.pageIndex = 0;
    elements.previewHost.hidden = false;

    if (canCreatePdf('word') && isLocalAppOrigin()) {
      try {
        const pdf = await convertToPdf(buffer, file.name);
        if (token !== state.renderToken) return;
        await renderPdfDocument(pdf, token);
        if (token !== state.renderToken) return;
        state.previewLoading = false;
        elements.previewLoading.hidden = true;
        updatePreviewControls();
        updatePlacementTools();
        updateProcessButton();
        return;
      } catch (error) {
        if (token !== state.renderToken) return;
        console.warn('PDF preview unavailable, falling back to DOCX renderer:', error);
      }
    }

    const rendered = await renderDocxFallback(file, token);
    if (!rendered || token !== state.renderToken) return;
    state.previewLoading = false;
    elements.previewLoading.hidden = true;
    elements.previewHost.hidden = false;
    updatePreviewControls();
    updatePlacementTools();
    updateProcessButton();
  } catch (error) {
    if (token !== state.renderToken) return;
    state.previewLoading = false;
    elements.previewLoading.hidden = true;
    elements.previewHost.hidden = true;
    elements.previewError.hidden = false;
    elements.previewErrorTitle.textContent = 'Не удалось открыть документ';
    elements.previewErrorText.textContent = `${relativePath(file)}: ${error?.message || 'Проверьте, что файл не повреждён и имеет формат DOCX.'}`;
    console.error(`Не удалось открыть DOCX «${relativePath(file)}» для предпросмотра:`, error);
    setPreviewStatus('', false);
    updateProcessButton();
  }
}

function changePage(nextPage) {
  const target = Math.max(0, Math.min(state.previewPageCount - 1, nextPage));
  if (target === state.pageIndex) return;
  state.pageIndex = target;
  state.selectedPlacementId = null;
  if (state.previewMode === 'docx') {
    state.docxPages.forEach((page, index) => { page.hidden = index !== state.pageIndex; });
    renderPlacementOverlays();
  } else if (state.previewMode === 'pdf') {
    renderCurrentPdfPage(state.renderToken).catch((error) => showToast(error.message, 'error'));
  }
  updatePreviewControls();
  updatePlacementTools();
}

function changeZoom(delta) {
  state.zoom = Math.max(0.55, Math.min(1.3, Math.round((state.zoom + delta) * 100) / 100));
  elements.zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;
  if (state.previewMode === 'docx') {
    elements.docxPreviewMount.style.zoom = String(state.zoom);
  } else if (state.previewMode === 'pdf') {
    renderCurrentPdfPage(state.renderToken).catch((error) => showToast(error.message, 'error'));
  }
}

function processSourceFolder(files) {
  state.folderSelected = true;
  state.sourceFiles = files.filter(isSupportedDocument).sort((a, b) => {
    const aPath = a.webkitRelativePath || a.name;
    const bPath = b.webkitRelativePath || b.name;
    return aPath.localeCompare(bPath, 'ru');
  });
  state.docxFiles = state.sourceFiles.filter((file) => extensionOf(file) === 'docx');
  state.powerPointFiles = state.sourceFiles.filter((file) => ['ppt', 'pptx'].includes(extensionOf(file)));
  const previousRootName = state.rootName;
  state.rootName = files.find((file) => file.webkitRelativePath)?.webkitRelativePath.split('/')[0] || 'Выбранная папка';
  // Папка результата выбиралась для другого набора: спросим заново, начав с того же места.
  if (previousRootName && previousRootName !== state.rootName) elements.folderPathInput.value = '';
  state.placements = [];
  state.selectedPlacementId = null;
  state.cellSelectionMode = false;
  state.selectedCellAnchor = null;
  state.tableTargetMappingError = null;
  state.lastZipBlob = null;
  state.lastResult = null;
  elements.resultsPanel.hidden = true;
  elements.downloadAgainButton.hidden = true;
  renderFolderSummary();
  renderSampleSelect();
  if (state.docxFiles.length) {
    elements.emptyState.hidden = true;
    elements.noDocxState.hidden = true;
    setSampleFile(state.docxFiles[0]);
  } else {
    state.sampleFile = null;
    state.wordAnalysis = null;
    state.previewMode = null;
    state.previewPageCount = 1;
    state.docxPages = [];
    state.pdfDocument = null;
    elements.previewHost.hidden = true;
    elements.previewLoading.hidden = true;
    elements.previewError.hidden = true;
    elements.emptyState.hidden = true;
    elements.noDocxState.hidden = false;
    setPreviewStatus('', false);
  }
  updatePlacementTools();
  updateProcessButton();
  if (!state.sourceFiles.length) showToast('В папке не найдены DOCX, PPTX или PPT.', 'error');
}

function formatElapsedTime(milliseconds) {
  const totalSeconds = Math.floor(Math.max(0, milliseconds) / 1000);
  const hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor((totalSeconds % 3600) / 60);
  const seconds = totalSeconds % 60;
  return hours
    ? `${String(hours).padStart(2, '0')}:${String(minutes).padStart(2, '0')}:${String(seconds).padStart(2, '0')}`
    : `${String(minutes).padStart(2, '0')}:${String(seconds).padStart(2, '0')}`;
}

function updateElapsedTime() {
  const elapsed = state.timerAccumulatedMs + (state.timerRunning ? performance.now() - state.timerStartedAt : 0);
  elements.elapsedTime.textContent = formatElapsedTime(elapsed);
}

function startElapsedTimer() {
  clearInterval(state.timerInterval);
  state.timerAccumulatedMs = 0;
  state.timerStartedAt = performance.now();
  state.timerRunning = true;
  updateElapsedTime();
  state.timerInterval = setInterval(updateElapsedTime, 1000);
}

function pauseElapsedTimer() {
  if (!state.timerRunning) return;
  state.timerAccumulatedMs += performance.now() - state.timerStartedAt;
  state.timerRunning = false;
  updateElapsedTime();
}

function resumeElapsedTimer() {
  if (state.timerRunning) return;
  state.timerStartedAt = performance.now();
  state.timerRunning = true;
  updateElapsedTime();
}

function finishElapsedTimer() {
  pauseElapsedTimer();
  clearInterval(state.timerInterval);
  state.timerInterval = null;
}

function setProcessing(value) {
  state.processing = value;
  if (value) {
    state.pauseRequested = false;
    state.paused = false;
    state.stopRequested = false;
    state.resumeProcessing = null;
    state.pausedProgressMessage = '';
    elements.pauseButton.textContent = 'Пауза';
    elements.pauseButton.disabled = false;
    elements.stopButton.disabled = false;
    elements.batchControls.hidden = false;
    startElapsedTimer();
  } else {
    finishElapsedTimer();
    state.pauseRequested = false;
    state.paused = false;
    state.resumeProcessing = null;
    state.pausedProgressMessage = '';
    elements.batchControls.hidden = true;
    elements.pauseButton.disabled = false;
    elements.stopButton.disabled = false;
  }
  elements.progressWrap.hidden = !value;
  elements.resultsPanel.hidden = !value && !state.lastResult;
  elements.chooseFolderButton.disabled = value;
  elements.changeFolderButton.disabled = value;
  elements.emptyChooseFolderButton.disabled = value;
  elements.folderInput.disabled = value;
  elements.addImagesButton.disabled = value;
  elements.imageInput.disabled = value;
  elements.sampleSelect.disabled = value || state.docxFiles.length === 0;
  elements.wordPdfOption.disabled = value || !canCreatePdf('word');
  for (const input of elements.engineInputs) input.disabled = value || (input.value === 'msoffice' && !isLocalAppOrigin());
  elements.powerPointPdfOption.disabled = value || !canCreatePdf('powerPoint');
  elements.cellFallbackOption.disabled = value;
  updateKeepDocxOption();
  updateDirectSaveOption();
  elements.previewHost.style.pointerEvents = value ? 'none' : '';
  elements.assetList.classList.toggle('locked', value);
  elements.placementWidth.disabled = value;
  elements.deletePlacementButton.disabled = value;
  updatePreviewControls();
  updateTableAnchorControls();
  updateProcessButton();
}

function updateProgress(completed, total, label) {
  const percentage = total > 0 ? Math.round((completed / total) * 100) : 0;
  state.progressCompleted = completed;
  state.progressTotal = total;
  state.progressMessage = label;
  elements.progressFill.style.width = `${percentage}%`;
  elements.progressLabel.textContent = label;
}

async function waitForProcessingResume() {
  if (state.stopRequested) return false;
  if (!state.pauseRequested) return true;
  state.paused = true;
  state.pausedProgressMessage ||= state.progressMessage;
  pauseElapsedTimer();
  elements.pauseButton.textContent = 'Продолжить';
  updateProgress(state.progressCompleted, state.progressTotal, 'Пауза. Обработка приостановлена.');
  while (state.pauseRequested && !state.stopRequested) {
    await new Promise((resolve) => { state.resumeProcessing = resolve; });
  }
  state.resumeProcessing = null;
  state.paused = false;
  if (state.stopRequested) return false;
  resumeElapsedTimer();
  elements.pauseButton.textContent = 'Пауза';
  updateProgress(state.progressCompleted, state.progressTotal, state.pausedProgressMessage || 'Продолжаем…');
  state.pausedProgressMessage = '';
  return true;
}

function toggleBatchPause() {
  if (!state.processing || state.stopRequested) return;
  if (state.paused) {
    state.pauseRequested = false;
    state.paused = false;
    resumeElapsedTimer();
    if (state.archiveStream) state.archiveStream.resume();
    else state.resumeProcessing?.();
    elements.pauseButton.textContent = 'Пауза';
    updateProgress(state.progressCompleted, state.progressTotal, state.pausedProgressMessage || 'Продолжаем…');
    state.pausedProgressMessage = '';
    return;
  }
  if (state.pauseRequested) {
    state.pauseRequested = false;
    elements.pauseButton.textContent = 'Пауза';
    updateProgress(state.progressCompleted, state.progressTotal, state.pausedProgressMessage || 'Пауза отменена.');
    state.pausedProgressMessage = '';
    return;
  }
  state.pauseRequested = true;
  state.pausedProgressMessage = state.progressMessage;
  if (state.archiveStream) {
    state.paused = true;
    pauseElapsedTimer();
    state.archiveStream.pause();
    elements.pauseButton.textContent = 'Продолжить';
    updateProgress(state.progressCompleted, state.progressTotal, 'Пауза. Сборка архива приостановлена.');
    return;
  }
  elements.pauseButton.textContent = 'Приостановка…';
  updateProgress(state.progressCompleted, state.progressTotal, 'Пауза применится после текущего файла или PDF-пакета…');
}

function stopBatch() {
  if (!state.processing || state.stopRequested) return;
  state.stopRequested = true;
  state.pauseRequested = false;
  state.currentPdfController?.abort();
  if (state.archiveStream && state.paused) {
    state.paused = false;
    resumeElapsedTimer();
    state.archiveStream.resume();
  }
  state.resumeProcessing?.();
  state.resumeProcessing = null;
  elements.pauseButton.disabled = true;
  elements.stopButton.disabled = true;
  updateProgress(state.progressCompleted, state.progressTotal, 'Останавливаемся после текущей операции…');
}

function addResultLine(name, status, message = '') {
  if (state.directSaveRun) {
    const category = status === 'success' ? 'success' : 'issues';
    const limit = category === 'success' ? 100 : 200;
    if (state.resultLinesShown[category] >= limit) {
      state.omittedResultLines[category] += 1;
      return null;
    }
    state.resultLinesShown[category] += 1;
  }
  const item = document.createElement('li');
  fillResultLine(item, name, status, message);
  elements.resultList.appendChild(item);
  return item;
}

function fillResultLine(item, name, status, message) {
  item.className = status;
  const marker = document.createElement('span');
  marker.className = 'result-status';
  marker.textContent = status === 'error' ? '×' : status === 'warning' ? '!' : '✓';
  const label = document.createElement('span');
  label.className = 'result-name';
  label.textContent = message ? `${name} — ${message}` : name;
  item.replaceChildren(marker, label);
}

function addOmittedResultSummary() {
  const { success, issues } = state.omittedResultLines;
  if (!success && !issues) return;
  const item = document.createElement('li');
  item.className = 'result-omitted';
  item.textContent = [
    success ? `Успешных записей не показано: ${success}` : '',
    issues ? `Остальных замечаний не показано: ${issues}` : '',
  ].filter(Boolean).join(' · ');
  elements.resultList.appendChild(item);
}

function outputPathFor(file) {
  return relativePath(file).replace(/^\/+/, '');
}

function siblingPdfPath(file) {
  const path = outputPathFor(file);
  return path.replace(/\.(docx|pptx|ppt)$/i, '.pdf');
}

function uniqueNamedPath(requestedPath, label, isTaken) {
  if (!isTaken(requestedPath)) return requestedPath;
  const slash = requestedPath.lastIndexOf('/');
  const directory = slash >= 0 ? requestedPath.slice(0, slash + 1) : '';
  const filename = slash >= 0 ? requestedPath.slice(slash + 1) : requestedPath;
  const dot = filename.lastIndexOf('.');
  const base = dot > 0 ? filename.slice(0, dot) : filename;
  const extension = dot > 0 ? filename.slice(dot) : '';
  let index = 1;
  let candidate = `${directory}${base} (${label})${extension}`;
  while (isTaken(candidate)) {
    index += 1;
    candidate = `${directory}${base} (${label} ${index})${extension}`;
  }
  return candidate;
}

function uniqueArchivePath(zip, requestedPath, label = 'копия') {
  return uniqueNamedPath(requestedPath, label, (candidate) => Boolean(zip.file(candidate)));
}

async function chooseOutputDirectory() {
  const parent = await window.showDirectoryPicker({ mode: 'readwrite' });
  const baseName = siblingOutputFolderName(state.rootName);
  let candidate = baseName;
  let index = 2;
  while (true) {
    try {
      await parent.getDirectoryHandle(candidate);
      candidate = `${baseName} (${index})`;
      index += 1;
    } catch (error) {
      if (error.name === 'TypeMismatchError') {
        candidate = `${baseName} (${index})`;
        index += 1;
        continue;
      }
      if (error.name !== 'NotFoundError') throw error;
      try {
        const handle = await parent.getDirectoryHandle(candidate, { create: true });
        return { name: candidate, save: (path, bytes, options) => writeFileToDirectory(handle, path, bytes, options) };
      } catch (createError) {
        if (!['TypeMismatchError', 'InvalidModificationError'].includes(createError.name)) throw createError;
        candidate = `${baseName} (${index})`;
        index += 1;
      }
    }
  }
}

async function convertFileToPdfBytes(input, name) {
  const controller = new AbortController();
  state.currentPdfController = controller;
  try {
    const pdfBlob = await convertToPdf(input, name, { signal: controller.signal });
    return new Uint8Array(await pdfBlob.arrayBuffer());
  } finally {
    if (state.currentPdfController === controller) state.currentPdfController = null;
  }
}

async function convertFilesToPdfBatch(jobs) {
  const controller = new AbortController();
  state.currentPdfController = controller;
  const requestZip = new JSZip();
  const ids = jobs.map((job, index) => String(index).padStart(4, '0'));
  try {
    jobs.forEach((job, index) => {
      const extension = extensionOf(job.file);
      requestZip.file(`${ids[index]}.${extension}`, job.bytes, { compression: 'STORE' });
    });
    const requestBody = await requestZip.generateAsync({ type: 'uint8array', compression: 'STORE' });
    const response = await fetch(`/api/convert-to-pdf-batch?engine=${state.engineId}`, {
      method: 'POST',
      headers: { 'content-type': 'application/zip' },
      body: requestBody,
      signal: controller.signal,
    });
    if (!response.ok) {
      const payload = await response.json().catch(() => ({}));
      throw new Error(payload.error || `Не удалось создать PDF-пакет (${response.status}).`);
    }
    const resultZip = await JSZip.loadAsync(await response.arrayBuffer());
    const manifestFile = resultZip.file('manifest.json');
    if (!manifestFile) throw new Error('Сервер не вернул отчёт PDF-пакета.');
    const manifest = JSON.parse(await manifestFile.async('string'));
    const results = [];
    for (let index = 0; index < jobs.length; index += 1) {
      const id = ids[index];
      const record = manifest.files?.[id];
      const pdfFile = resultZip.file(`${id}.pdf`);
      if (record?.ok && pdfFile) {
        results.push({ job: jobs[index], bytes: await pdfFile.async('uint8array'), error: null });
      } else {
        results.push({ job: jobs[index], bytes: null, error: record?.error || `${engineName()} не создал PDF для этого файла.` });
      }
    }
    return results;
  } finally {
    if (state.currentPdfController === controller) state.currentPdfController = null;
  }
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

function dateStamp() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

async function generateArchiveWithProgress(zip, onProgress) {
  try {
    return await generateArchive(zip, {
      onProgress,
      onStream: (stream) => { state.archiveStream = stream; },
    });
  } finally {
    state.archiveStream = null;
  }
}

async function processBatch() {
  if (state.processing) return;
  if (state.docxFiles.length && !state.placements.length) {
    showToast('Сначала разместите изображение на странице образца.', 'error');
    return;
  }
  if (state.docxFiles.length && (!state.wordAnalysis || state.placements.some((placement) => !placement.cellAnchor && placement.pageIndex >= state.wordAnalysis.pageCount))) {
    showToast('Выберите страницу с сохранённой точкой привязки в DOCX или укажите целевую ячейку таблицы.', 'error');
    return;
  }
  const doWordPdf = canCreatePdf('word') && elements.wordPdfOption.checked;
  const doPowerPointPdf = canCreatePdf('powerPoint') && elements.powerPointPdfOption.checked;
  const keepDocx = elements.keepDocxOption.checked;
  const cellFallback = elements.cellFallbackOption.checked;
  if (!state.docxFiles.length && !(state.powerPointFiles.length && doPowerPointPdf)) {
    showToast('Выберите DOCX для обработки или включите PDF для PowerPoint.', 'error');
    return;
  }
  if (state.docxFiles.length && !keepDocx && !doWordPdf) {
    showToast('Для DOCX не выбран результат: включите «Копию Word с изображениями» или PDF для Word.', 'error');
    return;
  }

  const directSave = elements.directSaveOption.checked;
  let outputDirectory = null;
  if (directSave) {
    state.processing = true;
    elements.processButton.disabled = true;
    try {
      outputDirectory = await openResultDirectory();
    } catch (error) {
      state.processing = false;
      updateDirectSaveOption();
      updateProcessButton();
      if (error.name === 'AbortError') showToast('Выбор папки отменён. Файлы не обрабатывались.');
      else showToast(`Не удалось открыть папку: ${error.message || 'проверьте разрешение браузера.'}`, 'error');
      return;
    }
    state.processing = false;
  }

  const wordFiles = [...state.docxFiles];
  const powerPointFiles = [...state.powerPointFiles];
  const placements = state.placements.map((placement) => ({ ...placement }));
  const assets = [...state.assets];
  const zip = directSave ? null : new JSZip();
  const usedOutputPaths = new Set();
  const report = [];
  const logRows = [];
  const logRowByFile = new Map();
  const ensureLogRow = (file) => {
    let row = logRowByFile.get(file);
    if (!row) {
      row = { file: outputPathFor(file), insertion: '—', docx: '—', pdf: '—', note: '' };
      logRowByFile.set(file, row);
      logRows.push(row);
    }
    return row;
  };
  let outputCount = 0;
  const tasks = wordFiles.length + (doPowerPointPdf ? powerPointFiles.length : 0);
  let completed = 0;
  const pendingWordPdfs = [];
  const pendingPowerPointPdfs = [];
  const pendingSize = (jobs) => jobs.reduce((total, job) => total + job.bytes.byteLength, 0);
  const shouldFlush = (jobs) => jobs.length >= MAX_PDF_BATCH_FILES || pendingSize(jobs) >= MAX_PDF_BATCH_BYTES;
  const shouldFlushBefore = (jobs, nextBytes) => jobs.length >= MAX_PDF_BATCH_FILES || pendingSize(jobs) + nextBytes > MAX_PDF_BATCH_BYTES;
  const reservePath = (requestedPath, label = 'копия') => directSave
    ? reserveUniqueFilePath(usedOutputPaths, requestedPath, label)
    : uniqueArchivePath(zip, requestedPath, label);
  // Готовые файлы, которые браузер не смог записать в папку: их нельзя терять, поэтому они уходят в ZIP.
  const rescue = directSave ? createRescueArchive({
    name: `Не записано в папку ${runStamp(new Date())}`,
    onArchive: (blob, filename) => {
      state.lastZipBlob = blob;
      state.lastZipName = filename;
      triggerDownload(blob, filename);
    },
  }) : null;
  let failedSavesInRow = 0;
  /** Сохраняет результат. Возвращает '' при успехе либо причину, по которой файл попал в запасной ZIP. */
  const saveOutput = async (name, bytes) => {
    if (!directSave) {
      zip.file(name, bytes);
      outputCount += 1;
      return '';
    }
    try {
      // Если подряд не записалось несколько файлов, повторы не помогают — не тратим на них время.
      await outputDirectory.save(name, bytes, failedSavesInRow >= 3 ? { attempts: 1 } : {});
      failedSavesInRow = 0;
      outputCount += 1;
      return '';
    } catch (error) {
      failedSavesInRow += 1;
      await rescue.add(name, bytes);
      return error.message || 'Браузер не смог записать файл в папку.';
    }
  };
  const addRowNote = (row, note) => {
    if (row && !row.note.includes(note)) row.note = [row.note, note].filter(Boolean).join(' | ');
  };
  const rescuedItems = new Map();
  const recordRescued = (name, row, column, reason) => {
    if (row) row[column] = RESCUED;
    addRowNote(row, reason);
    const message = `${column === 'pdf' ? 'PDF' : 'DOCX'} готов, но не записан в папку — будет в отдельном ZIP. ${reason}`;
    const entry = { name, status: 'warning', message };
    report.push(entry);
    rescuedItems.set(name, { entry, row, column, line: addResultLine(name, 'warning', message) });
  };
  /** Связь с папкой могла вернуться: перед сборкой ZIP ещё раз пробуем записать то, что не записалось. */
  const retryRescued = async () => {
    if (!rescue?.pending) return;
    updateProgress(completed, tasks, `Повторно записываем в папку: ${rescue.pending}…`);
    let failures = 0;
    await rescue.retry(async (name, bytes) => {
      if (failures >= 3) return false;
      try {
        await outputDirectory.save(name, bytes, failures ? { attempts: 1 } : {});
      } catch {
        failures += 1;
        return false;
      }
      failures = 0;
      outputCount += 1;
      const { entry, row, column, line } = rescuedItems.get(name);
      const message = `${column === 'pdf' ? 'PDF' : 'DOCX'} записан в папку при повторной попытке`;
      Object.assign(entry, { status: 'success', message });
      if (row) row[column] = 'создан';
      addRowNote(row, 'записан при повторной попытке');
      if (line) fillResultLine(line, name, 'success', message);
      return true;
    });
  };
  /** В конце перечитываем все файлы с диска: их могли испортить сам диск, антивирус или синхронизация. */
  const verifySaved = async () => {
    if (!outputDirectory?.verify || !outputCount) return;
    updateProgress(completed, tasks, 'Проверяем записанные файлы…');
    let name = 'Проверка файлов';
    try {
      const { checked, changed, outside } = await outputDirectory.verify();
      if (!changed.length) {
        const message = outside
          ? `файлов ${checked}, все открываются и в приложении, и в другой программе Windows`
          : `файлов ${checked}, приложение читает все; проверить их другой программой не удалось — откройте один PDF сами`;
        report.push({ name, status: outside ? 'success' : 'warning', message });
        addResultLine(name, outside ? 'success' : 'warning', message);
      }
      for (const { path, reason } of changed) {
        name = path;
        const message = `Файл записан, но открыть его не получится: ${reason}.`;
        report.push({ name, status: 'error', message });
        addResultLine(name, 'error', message);
      }
    } catch (error) {
      const message = `не выполнена: ${error.message}`;
      report.push({ name, status: 'warning', message });
      addResultLine(name, 'warning', message);
    }
  };
  const finishTask = () => {
    completed += 1;
    updateProgress(completed, tasks, `Обработано ${completed} из ${tasks}`);
    elements.resultsSummary.textContent = `${completed} из ${tasks}`;
  };
  const pdfJobName = (job) => job.kind === 'word' ? job.displayName : job.sourcePath;
  const recordPdfFailure = (job, message) => {
    const wordResultLost = job.kind === 'word' && !job.keepDocx;
    const status = job.kind === 'word' && !wordResultLost ? 'warning' : 'error';
    const text = job.kind === 'word'
      ? (wordResultLost ? `Вставка выполнена, но результат не сохранён — PDF не создан: ${message}` : `DOCX готов, PDF не создан: ${message}`)
      : message;
    report.push({ name: pdfJobName(job), status, message: text });
    addResultLine(pdfJobName(job), status, text);
    if (job.logRow) job.logRow.pdf = `ошибка: ${message}`;
    finishTask();
  };
  const recordPdfSuccess = async (job, bytes) => {
    try {
      const path = reservePath(job.requestedPath, job.kind === 'word' ? 'Word PDF' : 'PowerPoint');
      const rescueReason = await saveOutput(path, bytes);
      if (rescueReason) {
        recordRescued(path, job.logRow, 'pdf', rescueReason);
        finishTask();
        return;
      }
      if (job.logRow) job.logRow.pdf = 'создан';
      report.push({
        name: path,
        status: 'success',
        message: job.kind === 'word'
          ? (job.keepDocx ? 'PDF создан' : 'PDF создан (копия Word не сохранялась)')
          : 'PDF создан, презентация не изменена',
      });
      addResultLine(path, 'success', job.kind === 'word' ? (job.keepDocx ? 'PDF' : 'PDF · только PDF') : 'PDF · исходный файл не изменён');
    } catch (error) {
      recordPdfFailure(job, error.message || 'Не удалось сохранить PDF.');
      return;
    }
    finishTask();
  };
  const markPdfJobsStopped = (jobs) => {
    for (const job of jobs) {
      recordPdfFailure(job, 'Остановлено пользователем до сохранения PDF.');
      if (job.logRow) job.logRow.pdf = 'остановлено пользователем';
    }
  };
  const flushPdfJobs = async (jobs) => {
    const batches = chunkPdfJobs(jobs);
    let processedJobs = 0;
    for (const batch of batches) {
      if (!await waitForProcessingResume()) {
        markPdfJobsStopped(jobs.slice(processedJobs));
        return false;
      }
      const first = pdfJobName(batch[0]);
      updateProgress(completed, tasks, `Создаём PDF-пакет: ${batch.length} файл(ов), начиная с ${first}`);
      let results;
      try {
        if (batch.length === 1 && batch[0].bytes.byteLength > MAX_PDF_BATCH_BYTES) {
          const bytes = await convertFileToPdfBytes(batch[0].bytes, batch[0].file.name);
          results = [{ job: batch[0], bytes, error: null }];
        } else {
          results = await convertFilesToPdfBatch(batch);
        }
      } catch (error) {
        if (state.stopRequested || error.name === 'AbortError') {
          markPdfJobsStopped(jobs.slice(processedJobs));
          return false;
        }
        for (const job of batch) {
          recordPdfFailure(job, error.message || `Не удалось связаться с ${engineName()}.`);
          processedJobs += 1;
        }
        continue;
      }

      for (let index = 0; index < results.length; index += 1) {
        if (!await waitForProcessingResume()) {
          markPdfJobsStopped(jobs.slice(processedJobs));
          return false;
        }
        const result = results[index];
        if (result.error || !result.bytes) {
          recordPdfFailure(result.job, result.error || `${engineName()} не создал PDF.`);
        } else {
          await recordPdfSuccess(result.job, result.bytes);
        }
        processedJobs += 1;
      }
    }
    return !state.stopRequested;
  };
  const markPendingWordPdfsStopped = () => {
    if (pendingWordPdfs.length) markPdfJobsStopped(pendingWordPdfs.splice(0));
  };
  const markPendingPowerPointPdfsStopped = () => {
    if (pendingPowerPointPdfs.length) markPdfJobsStopped(pendingPowerPointPdfs.splice(0));
  };
  let runLogWritten = false;
  const writeRunLog = async () => {
    if (runLogWritten || !logRows.length) return;
    runLogWritten = true;
    try {
      const csv = buildRunLogCsv(logRows, { stopped: state.stopRequested });
      let logPath;
      if (directSave) {
        logPath = reserveUniqueFilePath(usedOutputPaths, runLogFileName(new Date()), 'лог');
        try {
          await outputDirectory.save(logPath, csv);
        } catch {
          await rescue.add(logPath, csv);
          const message = 'таблица обработки (CSV) не записана в папку — будет в отдельном ZIP';
          report.push({ name: logPath, status: 'warning', message });
          addResultLine(logPath, 'warning', message);
          return;
        }
      } else {
        logPath = uniqueArchivePath(zip, runLogFileName(new Date()), 'лог');
        zip.file(logPath, csv);
      }
      report.push({ name: logPath, status: 'success', message: 'таблица обработки (CSV)' });
      addResultLine(logPath, 'success', 'таблица обработки (CSV)');
    } catch (error) {
      const message = `Не удалось записать табличный лог: ${error.message || 'ошибка записи.'}`;
      report.push({ name: 'Лог обработки', status: 'warning', message });
      addResultLine('Лог обработки', 'warning', message);
    }
  };

  let directSaveFinished = false;
  /** Дописывает лог и отдаёт ZIP с файлами, которые не записались в папку. Повторный вызов ничего не делает. */
  const finishDirectSave = async () => {
    if (directSaveFinished) return;
    directSaveFinished = true;
    await writeRunLog();
    try {
      await rescue.finish();
    } catch (error) {
      const message = `Не удалось собрать ZIP с незаписанными файлами: ${error.message || 'ошибка архива.'}`;
      report.push({ name: rescue.name, status: 'error', message });
      addResultLine(rescue.name, 'error', message);
    }
  };

  state.lastZipBlob = null;
  state.lastZipName = '';
  state.lastResult = null;
  state.directSaveRun = directSave;
  state.resultLinesShown = { success: 0, issues: 0 };
  state.omittedResultLines = { success: 0, issues: 0 };
  elements.resultList.replaceChildren();
  elements.resultsTitle.textContent = 'Обработка документов';
  elements.resultsSummary.textContent = `0 из ${tasks}`;
  elements.downloadAgainButton.hidden = true;
  elements.resultsPanel.hidden = false;
  setProcessing(true);
  updateProgress(0, tasks, 'Подготовка файлов…');

  try {
    if (wordFiles.length) {
      for (const file of wordFiles) {
        if (!await waitForProcessingResume()) break;
        if (doWordPdf && pendingWordPdfs.length && shouldFlushBefore(pendingWordPdfs, file.size || 0)) {
          const continuing = await flushPdfJobs(pendingWordPdfs.splice(0));
          if (!continuing) break;
        }
        const requestedPath = outputPathFor(file);
        const row = ensureLogRow(file);
        const displayName = keepDocx
          ? (directSave ? reservePath(requestedPath, 'DOCX') : requestedPath)
          : requestedPath;
        let modified = null;
        let inserted = false;
        try {
          updateProgress(completed, tasks, `Добавляем изображения: ${displayName}`);
          let input = await file.arrayBuffer();
          const insertEvents = [];
          modified = await addImagesToDocx(input, placements, assets, {
            cellAnchorFallback: cellFallback ? 'page' : 'error',
            events: insertEvents,
          });
          input = null;
          inserted = true;
          const hasCellAnchor = placements.some((placement) => placement.cellAnchor);
          if (insertEvents.length) {
            row.insertion = 'по позиции страницы (ячейка не найдена)';
            row.note = insertEvents.map((event) => event.message).join(' | ');
          } else {
            row.insertion = hasCellAnchor ? 'по ячейке' : 'по странице';
          }
          if (keepDocx) {
            const rescueReason = await saveOutput(displayName, modified);
            if (rescueReason) {
              recordRescued(displayName, row, 'docx', rescueReason);
            } else {
              row.docx = 'создан';
              report.push({
                name: displayName,
                status: 'success',
                message: insertEvents.length ? 'DOCX создан (ячейка не найдена — вставка по позиции страницы)' : 'DOCX создан',
              });
              addResultLine(displayName, 'success', insertEvents.length ? 'DOCX · ячейка не найдена, вставка по странице' : 'DOCX');
            }
          } else {
            row.docx = 'не сохранялся (только PDF)';
          }

          if (doWordPdf) {
            pendingWordPdfs.push({
              kind: 'word',
              file,
              displayName,
              requestedPath: siblingPdfPath(file),
              bytes: modified,
              keepDocx,
              logRow: row,
            });
          } else {
            finishTask();
          }
        } catch (error) {
          const message = error.message || 'Не удалось обработать DOCX';
          if (inserted) {
            row.docx = `ошибка: ${message}`;
          } else {
            row.insertion = `ошибка: ${message}`;
            row.docx = 'не создан';
          }
          row.note = message;
          report.push({ name: displayName, status: 'error', message });
          addResultLine(displayName, 'error', message);
          finishTask();
        } finally {
          modified = null;
        }
        if (doWordPdf && shouldFlush(pendingWordPdfs)) {
          const continuing = await flushPdfJobs(pendingWordPdfs.splice(0));
          if (!continuing) break;
        }
        if (state.stopRequested) break;
      }
      if (pendingWordPdfs.length) {
        if (state.stopRequested) markPendingWordPdfsStopped();
        else await flushPdfJobs(pendingWordPdfs.splice(0));
      }
    }

    if (doPowerPointPdf && !state.stopRequested) {
      for (const file of powerPointFiles) {
        if (!await waitForProcessingResume()) break;
        if (pendingPowerPointPdfs.length && shouldFlushBefore(pendingPowerPointPdfs, file.size || 0)) {
          const continuing = await flushPdfJobs(pendingPowerPointPdfs.splice(0));
          if (!continuing) break;
        }
        try {
          updateProgress(completed, tasks, `Подготавливаем PDF: ${outputPathFor(file)}`);
          const row = ensureLogRow(file);
          const bytes = new Uint8Array(await file.arrayBuffer());
          pendingPowerPointPdfs.push({
            kind: 'powerpoint',
            file,
            sourcePath: outputPathFor(file),
            requestedPath: siblingPdfPath(file),
            bytes,
            logRow: row,
          });
        } catch (error) {
          const message = error.message || 'Не удалось прочитать презентацию.';
          const row = ensureLogRow(file);
          row.pdf = `ошибка: ${message}`;
          report.push({ name: outputPathFor(file), status: 'error', message });
          addResultLine(outputPathFor(file), 'error', message);
          finishTask();
        }
        if (shouldFlush(pendingPowerPointPdfs)) {
          const continuing = await flushPdfJobs(pendingPowerPointPdfs.splice(0));
          if (!continuing) break;
        }
        if (state.stopRequested) break;
      }
      if (pendingPowerPointPdfs.length) {
        if (state.stopRequested) markPendingPowerPointPdfsStopped();
        else await flushPdfJobs(pendingPowerPointPdfs.splice(0));
      }
    } else if (state.stopRequested) {
      markPendingPowerPointPdfsStopped();
    }

    let stopped = state.stopRequested;
    await retryRescued();
    await verifySaved();
    // Считаем до записи лога: сам лог — не результат обработки.
    const rescuedCount = rescue?.count || 0;
    if (directSave) await finishDirectSave();
    if (outputCount === 0 && rescuedCount === 0) {
      state.lastResult = { report, outputCount, directSave, outputFolderName: outputDirectory?.name || null, stopped, errorMessage: stopped ? '' : 'Не удалось создать результат. Проверьте сообщения выше.' };
      elements.resultsTitle.textContent = stopped ? 'Обработка остановлена' : 'Не удалось создать результат';
      elements.resultsSummary.textContent = stopped
        ? 'Остановлено пользователем; готовых файлов нет'
        : directSave ? 'Нет файлов для сохранения' : 'Нет файлов для архива';
      if (!report.length) addResultLine(stopped ? 'Обработка остановлена' : 'Нет созданных файлов', stopped ? 'warning' : 'error');
      if (!stopped) throw new Error('Ни один файл не был обработан. Проверьте сообщения выше.');
      updateProgress(completed, tasks, 'Остановлено пользователем. Готовых файлов нет.');
      return;
    }

    const errors = report.filter((item) => item.status === 'error').length;
    const warnings = report.filter((item) => item.status === 'warning').length;
    if (directSave) {
      const rescueName = rescuedCount ? (rescue.parts > 1 ? `${rescue.name} (частей: ${rescue.parts})` : `${rescue.name}.zip`) : '';
      const rescueLost = rescue.pending;
      const rescueHint = !rescuedCount ? ''
        : rescueLost ? `В папку не записалось файлов: ${rescuedCount}, а ZIP с ними собрать не удалось — повторите обработку в другую папку.`
          : `В папку не записалось файлов: ${rescuedCount}. Скачан архив с ними: «${rescueName}».`;
      state.lastResult = { report, outputCount, directSave, outputFolderName: outputDirectory?.fullPath || outputDirectory?.name || null, stopped, rescueHint };
      elements.resultsTitle.textContent = stopped
        ? 'Остановлено — частичный результат сохранён'
        : outputCount === 0 ? (rescueLost ? 'Файлы не удалось сохранить' : 'Папка не приняла файлы — скачан архив')
          : errors || warnings ? 'Файлы сохранены с замечаниями' : 'Готово — файлы сохранены';
      elements.resultsSummary.textContent = `${outputCount} файлов · папка «${outputDirectory.name}»${rescuedCount && !rescueLost ? ` · в ZIP ${rescuedCount}` : ''}${stopped ? ' · остановлено' : errors || warnings ? ` · ошибок ${errors}, замечаний ${warnings}` : ''}`;
      elements.downloadAgainButton.hidden = !(rescuedCount && !rescueLost && rescue.parts === 1);
      updateProgress(completed, tasks, stopped
        ? `Остановлено. Уже сохранённые файлы находятся в «${outputDirectory.name}»`
        : rescueHint || `Результаты сохранены в «${outputDirectory.fullPath || outputDirectory.name}»`);
      elements.runHint.textContent = stopped
        ? `Обработка остановлена. Уже сохранено файлов: ${outputCount}; проверьте список и папку «${outputDirectory.name}».`
        : errors || warnings
          ? `Сохранено файлов: ${outputCount}; ошибок: ${errors}, замечаний: ${warnings}. Проверьте список.`
          : `Готово. Файлы сохранены в «${outputDirectory.name}»; оригиналы не изменялись.`;
      return;
    }

    await writeRunLog();
    updateProgress(completed, tasks, stopped ? 'Собираем архив частичного результата…' : 'Упаковываем результаты в ZIP…');
    const archive = await generateArchiveWithProgress(zip, (metadata) => {
      elements.progressFill.style.width = `${Math.max(0, Math.min(100, Math.round(metadata.percent)))}%`;
      elements.progressLabel.textContent = `Собираем архив… ${Math.round(metadata.percent)}%`;
    });
    stopped = state.stopRequested;
    const archiveName = `Результат-${dateStamp()}.zip`;
    state.lastResult = { report, outputCount, directSave: false, stopped };
    state.lastZipBlob = archive;
    state.lastZipName = archiveName;
    triggerDownload(archive, archiveName);
    elements.resultsTitle.textContent = stopped
      ? 'Остановлено — частичный архив скачан'
      : errors || warnings ? 'Архив собран с замечаниями' : 'Готово — архив скачан';
    elements.resultsSummary.textContent = `${outputCount} файлов · ${formatBytes(archive.size)}${stopped ? ' · остановлено' : ''}`;
    elements.downloadAgainButton.hidden = false;
    updateProgress(completed, tasks, stopped ? `Частичный архив ${archiveName} скачан` : `Архив ${archiveName} скачан`);
    elements.runHint.textContent = stopped
      ? 'Обработка остановлена; скачан архив с уже подготовленными файлами.'
      : errors ? `Архив создан; ошибок: ${errors}. Проверьте отчёт.` : 'Архив готов. Оригиналы в выбранной папке не изменялись.';
  } catch (error) {
    if (!state.lastResult) {
      state.lastResult = { report, outputCount, directSave, outputFolderName: outputDirectory?.name || null, stopped: state.stopRequested, errorMessage: error.message || 'Не удалось собрать архив.' };
      elements.resultsTitle.textContent = state.stopRequested ? 'Обработка остановлена' : directSave ? 'Обработка прервана' : 'Обработка остановлена';
      elements.resultsSummary.textContent = directSave
        ? `${outputCount} файлов уже сохранено${outputDirectory?.name ? ` · папка «${outputDirectory.name}»` : ''}`
        : error.message || 'Не удалось собрать архив';
    }
    if (report.length === 0) addResultLine('Обработка', state.stopRequested ? 'warning' : 'error', error.message || 'Не удалось создать результат');
  } finally {
    if (directSave && outputDirectory) await finishDirectSave();
    addOmittedResultSummary();
    state.directSaveRun = false;
    setProcessing(false);
    elements.progressWrap.hidden = false;
  }
}

async function toggleCellSelectionMode() {
  if (state.processing) return;
  if (state.cellSelectionMode) {
    state.cellSelectionMode = false;
    refreshCellAnchorClasses();
    updateTableAnchorControls();
    return;
  }
  if (!state.sampleFile || !state.wordAnalysis?.tables?.length) return;

  if (state.previewMode !== 'docx') {
    const token = state.renderToken;
    state.previewLoading = true;
    elements.previewLoading.hidden = false;
    updateTableAnchorControls();
    try {
      const rendered = await renderDocxFallback(state.sampleFile, token);
      if (!rendered || token !== state.renderToken) return;
    } catch (error) {
      state.cellSelectionMode = false;
      if (state.pdfDocument && token === state.renderToken) {
        elements.docxPreviewMount.hidden = true;
        elements.pdfPreviewMount.hidden = false;
        await renderCurrentPdfPage(token).catch(() => {});
      }
      showToast(`Не удалось открыть структурный предпросмотр: ${error.message || 'ошибка DOCX.'}`, 'error');
      return;
    } finally {
      state.previewLoading = false;
      elements.previewLoading.hidden = true;
      elements.previewHost.hidden = false;
      updateTableAnchorControls();
    }
  }

  if (state.tableTargetMappingError) {
    showToast(state.tableTargetMappingError, 'error');
    updateTableAnchorControls();
    return;
  }
  state.cellSelectionMode = true;
  refreshCellAnchorClasses();
  updateTableAnchorControls();
}

function maybeClearPlacementsForSampleChange() {
  if (!state.placements.length) return true;
  const accepted = window.confirm('Положение изображений задано по образцу. При смене образца размещения будут удалены. Продолжить?');
  if (!accepted) return false;
  state.placements = [];
  state.selectedPlacementId = null;
  return true;
}

function attachEvents() {
  const openFolderPicker = () => elements.folderInput.click();
  elements.chooseFolderButton.addEventListener('click', openFolderPicker);
  elements.changeFolderButton.addEventListener('click', openFolderPicker);
  elements.emptyChooseFolderButton.addEventListener('click', openFolderPicker);
  elements.folderInput.addEventListener('change', () => {
    const files = Array.from(elements.folderInput.files || []);
    if (!files.length) return;
    processSourceFolder(files);
    elements.folderInput.value = '';
  });

  elements.addImagesButton.addEventListener('click', () => elements.imageInput.click());
  elements.imageInput.addEventListener('change', async () => {
    const files = Array.from(elements.imageInput.files || []);
    if (files.length) await addImages(files);
    elements.imageInput.value = '';
  });

  elements.sampleSelect.addEventListener('change', () => {
    const index = Number(elements.sampleSelect.value);
    const file = state.docxFiles[index];
    if (!file || file === state.sampleFile) return;
    if (!maybeClearPlacementsForSampleChange()) {
      renderSampleSelect();
      return;
    }
    invalidateResults();
    setSampleFile(file);
  });

  elements.placeImageButton.addEventListener('click', () => {
    if (state.activeAssetId) addPlacement(state.activeAssetId);
  });
  elements.tableAnchorButton.addEventListener('click', () => { void toggleCellSelectionMode(); });
  elements.clearTableAnchorButton.addEventListener('click', clearTableAnchor);
  elements.restorePdfPreviewButton.addEventListener('click', () => { void restorePdfPreview(); });
  elements.previousPageButton.addEventListener('click', () => changePage(state.pageIndex - 1));
  elements.nextPageButton.addEventListener('click', () => changePage(state.pageIndex + 1));
  elements.zoomOutButton.addEventListener('click', () => changeZoom(-0.1));
  elements.zoomInButton.addEventListener('click', () => changeZoom(0.1));
  elements.placementWidth.addEventListener('input', () => {
    const placement = getSelectedPlacement();
    if (!placement || placement.pageIndex !== state.pageIndex) return;
    const page = pageElementForCurrentPage();
    invalidateResults();
    placement.width = Number(elements.placementWidth.value) / 100;
    const pageRect = getPageDimensions(page);
    const element = page?.querySelector(`[data-placement-id="${CSS.escape(placement.id)}"]`);
    if (element) updatePlacementElement(element, placement, pageRect);
    elements.placementWidthLabel.textContent = `${Math.round(placement.width * 100)}%`;
    updateProcessButton();
  });
  elements.deletePlacementButton.addEventListener('click', () => {
    if (state.selectedPlacementId) removePlacement(state.selectedPlacementId);
  });
  elements.processButton.addEventListener('click', () => { void processBatch(); });
  elements.pauseButton.addEventListener('click', toggleBatchPause);
  elements.stopButton.addEventListener('click', stopBatch);
  elements.retryPreviewButton.addEventListener('click', () => {
    if (state.sampleFile && !state.processing) void loadPreview(state.sampleFile);
  });
  elements.downloadAgainButton.addEventListener('click', () => {
    if (state.lastZipBlob) triggerDownload(state.lastZipBlob, state.lastZipName || `Результат-${dateStamp()}.zip`);
  });
  const onExportOptionChange = () => {
    invalidateResults();
    updateProcessButton();
  };
  elements.wordPdfOption.addEventListener('change', () => {
    updateKeepDocxOption();
    onExportOptionChange();
  });
  elements.powerPointPdfOption.addEventListener('change', onExportOptionChange);
  elements.keepDocxOption.addEventListener('change', onExportOptionChange);
  elements.cellFallbackOption.addEventListener('change', onExportOptionChange);
  for (const input of elements.engineInputs) input.addEventListener('change', () => selectEngine(input.value));
  elements.refreshPdfButton.addEventListener('click', () => { void loadCapabilities({ refresh: true }); });
  elements.directSaveOption.addEventListener('change', () => {
    invalidateResults();
    updateDirectSaveOption();
    updateProcessButton();
  });
  elements.folderPathInput.addEventListener('input', () => {
    rememberFolderPath(elements.folderPathInput.value.trim());
    updateDirectSaveOption();
  });
  elements.folderPathButton.addEventListener('click', () => {
    pickFolderPath().catch((error) => showToast(error.message || 'Не удалось открыть список папок.', 'error'));
  });
  elements.helpButton.addEventListener('click', () => elements.helpDialog.showModal());
  elements.helpDialog.addEventListener('click', (event) => {
    if (event.target === elements.helpDialog) elements.helpDialog.close();
  });
  document.addEventListener('keydown', (event) => {
    if ((event.key === 'Delete' || event.key === 'Backspace') && state.selectedPlacementId && !document.querySelector('dialog[open]') && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) {
      event.preventDefault();
      removePlacement(state.selectedPlacementId);
    }
    if (event.key === 'Escape' && elements.helpDialog.open) elements.helpDialog.close();
  });
  if ('ResizeObserver' in window) {
    const resize = new ResizeObserver(() => {
      if (state.previewMode === 'pdf' && !state.previewLoading) {
        clearTimeout(resize.timer);
        resize.timer = setTimeout(() => renderCurrentPdfPage(state.renderToken).catch(() => {}), 100);
      }
    });
    resize.observe(elements.canvasArea);
  }
}

attachEvents();
renderAssets();
renderFolderSummary();
updatePrivacyNotice();
updateDirectSaveOption();
updatePreviewControls();
setPreviewSurface({ empty: true });
loadCapabilities();
