import { renderAsync } from 'docx-preview';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import JSZip from 'jszip';
import { addImagesToDocx, analyzeWordXml, getFioValueKey, getRightCellConditionAnchor, getSupportedImageExtension, getTableCellText, getTableCellTextFromDocx, pageCoordinateFallbackPlacements } from './docx.js';
import { createArchiveStream } from './archive.js';
import { buildProcessingLogCsv } from './log.js';
import { summarizeConditionalFallback } from './condition-results.js';
import { copyFilesToDirectory, reserveUniqueFilePathInDirectory, writeFileToDirectory } from './output.js';
import { buildProcessingPlan } from './processing-plan.js';
import { presentationPdfOutputPath, reservePresentationPdfOutputPath, siblingPdfOutputPath, wordDocxOutputPath } from './file-paths.js';
import {
  PRESENTATION_EXTENSIONS,
  SUPPORTED_DOCUMENT_EXTENSIONS,
  WORD_DOCUMENT_EXTENSIONS,
  WORD_DOCX_CONVERSION_EXTENSIONS,
} from './formats.js';
import {
  chunkPdfJobs,
  MAX_PDF_BATCH_BYTES,
  MAX_PDF_BATCH_FILES,
  OFFICE_CONVERSION_TIMEOUT_MINUTES,
  OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MINUTES,
} from './pdf-batch.js';
import { collectFailedSourceFiles } from './recovery.js';
import { getPlacementGeometryForAsset } from './placement-geometry.js';
import { createCellGuideDocx } from './docx-cell-guide.js';
import { buildPdfCellGuideLines, extractPdfCellGuideRectangles, pdfCellGuideRasterScale } from './pdf-cell-guide.js';
import { filterPdfEditorImages, findPdfEditorImageByTransform, getPdfEditorMetadata } from './pdf-editor-selection.js';
import {
  getPdfPreviewUnavailableReason,
  getWordConversionUnavailableReason,
  previewEngineLabel,
} from './preview-engine.js';
import './style.css';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

let pdfImageEditorModulePromise = null;
function loadPdfImageEditorModule() {
  if (!pdfImageEditorModulePromise) pdfImageEditorModulePromise = import('./pdf-image-editor.js');
  return pdfImageEditorModulePromise;
}

const desktopApp = /Electron\//i.test(navigator.userAgent);
const $ = (selector) => document.querySelector(selector);
const state = {
  sourceFiles: [],
  wordFiles: [],
  powerPointFiles: [],
  rootName: '',
  sourceFolderPath: '',
  folderSelected: false,
  assets: [],
  activeAssetId: null,
  placements: [],
  placementSourceFiles: new Map(),
  previewAssetByPlacement: new Map(),
  selectedPlacementId: null,
  cellSelectionMode: false,
  conditionCellSelectionMode: false,
  selectedCellAnchor: null,
  tableTargetMappingError: null,
  sampleFile: null,
  previewEditableFile: null,
  wordAnalysis: null,
  docxPages: [],
  docxPageSizes: [],
  pdfDocument: null,
  pdfPageSize: null,
  pdfPaper: null,
  pdfPreviewDiagnosticId: null,
  pdfCellSelectionOverlay: null,
  pdfCellGuide: null,
  pdfCellGuideLoad: null,
  cellSelectionPreparing: false,
  cellSelectionRequestId: 0,
  pdfPageRendering: false,
  pdfPageRenderRequestId: 0,
  renderedPdfPageIndex: -1,
  previewMode: null,
  previewPageCount: 1,
  pageIndex: 0,
  zoom: 0.85,
  capabilities: {
    apiAvailable: false,
    pdfExport: false,
    presentationPdf: false,
    docxConversion: false,
    docxEngines: { libreoffice: false, word: false },
    pdfEngines: { libreoffice: false, word: false, powerpoint: false },
    engineChoices: { libreoffice: false, office: false },
    markOfWebUnblock: false,
    hint: null,
  },
  markOfWebChecking: false,
  markOfWebStatus: '',
  markOfWebStatusError: false,
  conditionValuesScanRunning: false,
  reopenPlacementRulesAfterConditionCell: false,
  collectPlacementValuesAfterConditionCell: false,
  conditionValuesScanStatus: '',
  conditionValuesScanError: false,
  conditionValuesScanWarning: false,
  pdfEngine: null,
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
  pdfPreviewLoading: false,
  previewController: null,
  renderToken: 0,
  lastZipBlob: null,
  lastZipName: '',
  lastResult: null,
  failedFileCopies: [],
  copyingFailedFiles: false,
  outputDirectoryHandle: null,
  outputDirectoryId: '',
  outputDirectoryPath: '',
  outputDirectoryName: '',
  pdfEditorItems: [],
  pdfEditorExternalItems: [],
  pdfEditor: null,
  pdfEditorOpenRequestId: 0,
  pdfEditorSaveResolver: null,
};
const convertedWordFilesCache = new WeakMap();
const DOCX_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PREVIEW_PDF_TIMEOUT_MS = 90_000;
const DOCX_TAB_STOP_LAYOUT_DELAY_MS = 550;
const PDF_CELL_OVERLAY_UNAVAILABLE = 'Не удалось получить точные границы ячеек из PDF выбранного движка на текущей странице. Повторите выбор или обновите предпросмотр.';
const pdfPreviewDiagnosticsEnabled = import.meta.env.VITE_PDF_PREVIEW_DIAGNOSTICS === '1';
const PDF_IMAGE_OPERATOR_NAMES = [
  'paintImageMaskXObject',
  'paintImageMaskXObjectGroup',
  'paintImageXObject',
  'paintInlineImageXObject',
  'paintInlineImageXObjectGroup',
  'paintImageXObjectRepeat',
  'paintImageMaskXObjectRepeat',
];
const pdfImageOperatorIds = new Map(PDF_IMAGE_OPERATOR_NAMES
  .map((name) => [pdfjsLib.OPS[name], name])
  .filter(([operator]) => Number.isInteger(operator)));
const pdfImageOperatorSummaryCache = new WeakMap();
let officeDiagnosticSequence = 0;

function createOfficeDiagnosticId(scope) {
  officeDiagnosticSequence += 1;
  const time = Date.now().toString(36);
  return `browser-${scope}-${time}-${officeDiagnosticSequence.toString(36)}`;
}

function logOfficeDiagnostic(diagnosticId, message) {
  if (!pdfPreviewDiagnosticsEnabled) return;
  console.info(`[Office diagnostic ${diagnosticId}] ${message}`);
}

function elapsedOfficeDiagnosticMs(startedAt) {
  return Math.max(0, Math.round(performance.now() - startedAt));
}

async function logPdfImageOperatorSummary(page, pageNumber, diagnosticId) {
  const startedAt = performance.now();
  let summaryPromise = pdfImageOperatorSummaryCache.get(page);
  if (!summaryPromise) {
    summaryPromise = page.getOperatorList().then(({ fnArray = [] }) => {
      const counts = Object.fromEntries(PDF_IMAGE_OPERATOR_NAMES.map((name) => [name, 0]));
      for (const operator of fnArray) {
        const name = pdfImageOperatorIds.get(operator);
        if (name) counts[name] += 1;
      }
      return counts;
    });
    pdfImageOperatorSummaryCache.set(page, summaryPromise);
  }
  const counts = await summaryPromise;
  const total = Object.values(counts).reduce((sum, count) => sum + count, 0);
  const detail = PDF_IMAGE_OPERATOR_NAMES
    .filter((name) => counts[name] > 0)
    .map((name) => `${name}:${counts[name]}`)
    .join(',') || 'none';
  logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-image-operators elapsed_ms=${elapsedOfficeDiagnosticMs(startedAt)} page=${pageNumber} image_ops=${total} operators=${detail}`);
}

const elements = {
  privacyBadge: $('#privacyBadge'),
  privacyMessage: $('#privacyMessage'),
  directSaveOption: $('#directSaveOption'),
  directSaveNote: $('#directSaveNote'),
  outputDirectoryName: $('#outputDirectoryName'),
  outputDirectoryHint: $('#outputDirectoryHint'),
  chooseOutputDirectoryButton: $('#chooseOutputDirectoryButton'),
  outputNote: $('#outputNote'),
  folderInput: $('#folderInput'),
  chooseFolderButton: $('#chooseFolderButton'),
  emptyChooseFolderButton: $('#emptyChooseFolderButton'),
  changeFolderButton: $('#changeFolderButton'),
  folderName: $('#folderName'),
  folderHint: $('#folderHint'),
  fileSummary: $('#fileSummary'),
  motwControls: $('#motwControls'),
  unblockOfficeFilesButton: $('#unblockOfficeFilesButton'),
  unblockOfficeFilesFolderHint: $('#unblockOfficeFilesFolderHint'),
  unblockOfficeFilesStatus: $('#unblockOfficeFilesStatus'),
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
  pdfEngineSelect: $('#pdfEngineSelect'),
  pdfEngineNote: $('#pdfEngineNote'),
  wordPdfOption: $('#wordPdfOption'),
  cellFallbackOption: $('#cellFallbackOption'),
  cellFallbackNote: $('#cellFallbackNote'),
  powerPointPdfOption: $('#powerPointPdfOption'),
  wordPdfNote: $('#wordPdfNote'),
  powerPointPdfNote: $('#powerPointPdfNote'),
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
  tableAnchorPreviewNote: $('#tableAnchorPreviewNote'),
  clearTableAnchorButton: $('#clearTableAnchorButton'),
  conditionCellControls: $('#conditionCellControls'),
  conditionCellButton: $('#conditionCellButton'),
  conditionCellStatus: $('#conditionCellStatus'),
  clearConditionCellButton: $('#clearConditionCellButton'),
  placementTools: $('#placementTools'),
  placementSelect: $('#placementSelect'),
  placementModeSelect: $('#placementModeSelect'),
  placementConditionSettingsButton: $('#placementConditionSettingsButton'),
  placementRulesDialog: $('#placementRulesDialog'),
  closePlacementRulesDialog: $('#closePlacementRulesDialog'),
  donePlacementRulesButton: $('#donePlacementRulesButton'),
  choosePlacementValuesCellButton: $('#choosePlacementValuesCellButton'),
  placementValuesCellHint: $('#placementValuesCellHint'),
  collectPlacementValuesButton: $('#collectPlacementValuesButton'),
  placementValuesScanHint: $('#placementValuesScanHint'),
  placementValuesScanStatus: $('#placementValuesScanStatus'),
  placementFallbackAsset: $('#placementFallbackAsset'),
  placementRuleList: $('#placementRuleList'),
  placementRuleCount: $('#placementRuleCount'),
  addPlacementRuleButton: $('#addPlacementRuleButton'),
  placementPreviewControl: $('#placementPreviewControl'),
  placementPreviewAsset: $('#placementPreviewAsset'),
  placementPreviewStatus: $('#placementPreviewStatus'),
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
  failedFileCopyActions: $('#failedFileCopyActions'),
  failedFileCopyNote: $('#failedFileCopyNote'),
  copyFailedFilesButton: $('#copyFailedFilesButton'),
  downloadAgainButton: $('#downloadAgainButton'),
  pdfEditorButton: $('#pdfEditorButton'),
  pdfEditorDialog: $('#pdfEditorDialog'),
  pdfEditorCloseButton: $('#pdfEditorCloseButton'),
  pdfEditorChooseView: $('#pdfEditorChooseView'),
  pdfEditorWorkspace: $('#pdfEditorWorkspace'),
  pdfEditorSelect: $('#pdfEditorSelect'),
  pdfEditorImportButton: $('#pdfEditorImportButton'),
  pdfEditorFileInput: $('#pdfEditorFileInput'),
  pdfEditorOpenButton: $('#pdfEditorOpenButton'),
  pdfEditorSelectionStatus: $('#pdfEditorSelectionStatus'),
  pdfEditorReturnButton: $('#pdfEditorReturnButton'),
  pdfEditorActiveTitle: $('#pdfEditorActiveTitle'),
  pdfEditorImageSelect: $('#pdfEditorImageSelect'),
  pdfEditorAddImageButton: $('#pdfEditorAddImageButton'),
  pdfEditorImageFileInput: $('#pdfEditorImageFileInput'),
  pdfEditorDeleteImageButton: $('#pdfEditorDeleteImageButton'),
  pdfEditorScaleInput: $('#pdfEditorScaleInput'),
  pdfEditorScaleLabel: $('#pdfEditorScaleLabel'),
  pdfEditorPreviousPageButton: $('#pdfEditorPreviousPageButton'),
  pdfEditorNextPageButton: $('#pdfEditorNextPageButton'),
  pdfEditorPageLabel: $('#pdfEditorPageLabel'),
  pdfEditorPageHost: $('#pdfEditorPageHost'),
  pdfEditorStatus: $('#pdfEditorStatus'),
  pdfEditorSaveButton: $('#pdfEditorSaveButton'),
  pdfEditorSaveDialog: $('#pdfEditorSaveDialog'),
  pdfEditorSaveCopyButton: $('#pdfEditorSaveCopyButton'),
  pdfEditorReplaceButton: $('#pdfEditorReplaceButton'),
  pdfEditorSaveNote: $('#pdfEditorSaveNote'),
  pdfEditorCancelSaveButton: $('#pdfEditorCancelSaveButton'),
  helpButton: $('#helpButton'),
  helpDialog: $('#helpDialog'),
  helpDialogNote: $('#helpDialogNote'),
};

function isSupportedDocument(file) {
  const path = file.webkitRelativePath || file.name;
  const parts = path.split('/');
  if (parts.some((part) => part.startsWith('.') || part === '__MACOSX') || file.name.startsWith('~$')) return false;
  const extension = file.name.split('.').pop()?.toLowerCase();
  return SUPPORTED_DOCUMENT_EXTENSIONS.includes(extension);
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

function pdfEngineLabel(engine = state.pdfEngine, fileKind = 'word') {
  if (engine === 'word') return fileKind === 'powerpoint' ? 'Microsoft PowerPoint' : 'Microsoft Word';
  if (engine === 'libreoffice') return 'LibreOffice';
  return 'движок не выбран';
}

function pdfEngineChoiceLabel(engine = state.pdfEngine) {
  if (engine === 'word') return 'Microsoft Office';
  if (engine === 'libreoffice') return 'LibreOffice';
  return 'не выбран';
}

function requireSelectedConversionEngine(engine = state.pdfEngine) {
  if (engine !== 'libreoffice' && engine !== 'word') {
    throw new Error('Перед конвертацией явно выберите LibreOffice или Microsoft Office.');
  }
  return engine;
}

function isPdfEngineAvailable(engine) {
  return Boolean(state.capabilities.pdfEngines?.[engine]
    ?? (engine === 'libreoffice' && state.capabilities.pdfExport));
}

function isPdfEngineChoiceAvailable(engine = state.pdfEngine) {
  return engine === 'libreoffice'
    ? Boolean(state.capabilities.engineChoices?.libreoffice ?? isPdfEngineAvailable('libreoffice'))
    : engine === 'word'
      ? Boolean(state.capabilities.engineChoices?.office ?? (isPdfEngineAvailable('word') || isPdfEngineAvailable('powerpoint')))
      : false;
}

function hasWordPdfEngine() {
  if (state.pdfEngine === 'word') return isPdfEngineAvailable('word');
  if (state.pdfEngine === 'libreoffice') return isPdfEngineAvailable('libreoffice');
  return false;
}

function canCreatePresentationPdf() {
  if (state.pdfEngine === 'word') return isPdfEngineAvailable('powerpoint');
  if (state.pdfEngine === 'libreoffice') return isPdfEngineAvailable('libreoffice');
  return false;
}

function docxConversionEngineLabel(engine = state.pdfEngine) {
  if (engine !== 'word' && engine !== 'libreoffice') return null;
  if (!state.capabilities.docxEngines?.[engine]) return null;
  return engine === 'word' ? 'Microsoft Word' : 'LibreOffice';
}

function updatePrivacyNotice() {
  const local = isLocalAppOrigin();
  const selectedEngine = state.pdfEngine
    ? `Выбранный движок конвертации: ${previewEngineLabel(state.pdfEngine)}.`
    : 'Движок конвертации не выбран.';
  const previewNote = !local
    ? 'В удалённом браузере показывается структурный DOCX-предпросмотр; PDF через локальный Word/LibreOffice недоступен.'
    : state.pdfEngine
      ? `Страница предпросмотра готовится PDF через ${previewEngineLabel(state.pdfEngine)}; структура DOCX используется для выбора таблиц. При ошибке конвертации остаётся DOCX-резерв.`
      : 'Для предпросмотра PDF выберите движок; пока показывается структурный браузерный DOCX.';
  elements.privacyBadge.dataset.mode = local ? 'local' : 'remote';
  elements.privacyMessage.textContent = desktopApp ? 'Локальная обработка' : local ? 'Обработка локальная' : 'Удалённый сервер';
  elements.privacyBadge.title = `${previewNote} ${selectedEngine}`;
  const processingNote = desktopApp
    ? `В настольном приложении документы обрабатываются локально. ${previewNote} ${selectedEngine} применяется для DOC/ODT-конвертации и PDF-экспорта: LibreOffice либо Microsoft Office (Word для документов и PowerPoint для презентаций). Междвижкового переключения нет.`
    : local
      ? `При запуске через Start.bat документы обрабатываются локально. ${previewNote} ${selectedEngine} применяется для DOC/ODT-конвертации и PDF-экспорта; LibreOffice обрабатывает документы и презентации, а Microsoft Office использует Word для документов и PowerPoint для презентаций. Междвижкового переключения нет.`
      : `${previewNote} DOC/ODT-конвертация требует локального приложения через Start.bat. ${selectedEngine} используется для пакетных конвертаций, доступных локальной службе.`;
  const saveNote = desktopApp
    ? 'ZIP сохраняется в системную папку «Загрузки»; для прямой записи выберите папку в приложении.'
    : 'В браузере ZIP скачивается согласно настройкам загрузки; прямая запись в папку доступна в актуальном Chrome/Edge по HTTPS или localhost.';
  const pdfTimeoutNote = `Пакетный запуск PDF ограничен ${OFFICE_CONVERSION_TIMEOUT_MINUTES} минутами; файлы без результата повторяются отдельно до ${OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MINUTES} минут на файл.`;
  elements.helpDialogNote.textContent = `${saveNote} ${processingNote} ${pdfTimeoutNote} Во время работы показывается таймер; обработку можно поставить на паузу или остановить. PDF создаются группами до ${MAX_PDF_BATCH_FILES} файлов за пакет. Если выбранный движок или необходимый компонент отсутствует, соответствующий файл не будет обработан — запасной движок не запускается.`;
}

function supportsDirectFolderSave() {
  if (desktopApp) {
    return typeof window.docxSignDesktop?.selectOutputDirectory === 'function'
      && typeof window.docxSignDesktop?.reserveOutputPath === 'function'
      && typeof window.docxSignDesktop?.writeOutputFile === 'function';
  }
  return window.isSecureContext && typeof window.showDirectoryPicker === 'function';
}

function hasSelectedOutputDirectory() {
  return desktopApp
    ? Boolean(state.outputDirectoryId && state.outputDirectoryPath)
    : Boolean(state.outputDirectoryHandle);
}

function selectedOutputDirectoryLabel() {
  return desktopApp ? state.outputDirectoryPath : state.outputDirectoryHandle?.name || '';
}

function updateFailedFileCopyActions() {
  const failedCount = state.failedFileCopies.length;
  const canChooseDirectory = supportsDirectFolderSave();
  elements.failedFileCopyActions.hidden = failedCount === 0 || state.processing;
  elements.failedFileCopyNote.textContent = state.copyingFailedFiles
    ? 'Копирование исходных файлов; сохраняем структуру подпапок…'
    : canChooseDirectory
      ? `Найдено файлов: ${failedCount}. Скопируются исходники, структура подпапок сохранится.`
      : desktopApp
        ? `Найдено файлов: ${failedCount}. Выбор папки недоступен в этом окне приложения.`
        : `Найдено файлов: ${failedCount}. Для выбора папки откройте приложение в Chrome/Edge по HTTPS или localhost.`;
  elements.copyFailedFilesButton.disabled = !canChooseDirectory || state.processing || state.copyingFailedFiles;
  elements.copyFailedFilesButton.textContent = state.copyingFailedFiles
    ? 'Копирование…'
    : `Скопировать проблемные файлы (${failedCount})…`;
}

function updateDirectSaveOption() {
  const supported = supportsDirectFolderSave();
  const selectedName = selectedOutputDirectoryLabel();
  const hasSelectedDirectory = hasSelectedOutputDirectory();
  elements.directSaveOption.disabled = !supported || state.processing || state.copyingFailedFiles;
  elements.directSaveNote.textContent = supported
    ? hasSelectedDirectory
      ? desktopApp ? 'Папка назначения выбрана' : `Папка назначения: «${selectedName}»`
      : 'Выберите любой диск и папку для результатов'
    : desktopApp ? 'Выбор папки недоступен в этом окне приложения' : 'Нужен Chrome/Edge и защищённый адрес (HTTPS или localhost)';
  elements.directSaveOption.title = supported
    ? hasSelectedDirectory ? `Результаты будут сохранены в выбранную папку «${selectedName}».` : 'Выберите, куда сохранять результаты; исходная папка не меняется.'
    : desktopApp
      ? 'В этом окне приложения недоступен выбор папки для прямого сохранения.'
      : 'Выбор папки доступен в актуальном Chrome или Edge при запуске на HTTPS или localhost.';
  elements.chooseOutputDirectoryButton.disabled = !supported || state.processing || state.copyingFailedFiles;
  elements.chooseOutputDirectoryButton.textContent = hasSelectedDirectory ? 'Изменить папку…' : 'Выбрать диск и папку…';
  elements.downloadAgainButton.textContent = desktopApp ? 'Сохранить архив ещё раз' : 'Скачать архив ещё раз';
  elements.outputDirectoryName.textContent = elements.directSaveOption.checked
    ? selectedName || 'Папка сохранения не выбрана'
    : desktopApp ? 'ZIP-архив · системная папка «Загрузки»' : 'ZIP-архив · папка загрузок браузера';
  elements.outputDirectoryName.title = elements.directSaveOption.checked ? selectedName : '';
  elements.outputDirectoryHint.textContent = !supported
    ? desktopApp
      ? 'В этом окне приложения недоступен выбор папки для прямого сохранения.'
      : 'Для выбора папки откройте приложение в Chrome или Edge по HTTPS либо через Start.bat.'
    : elements.directSaveOption.checked
      ? hasSelectedDirectory
        ? desktopApp
          ? 'Результаты будут записаны в папку по указанному полному пути; структура подпапок документов сохранится.'
          : 'Браузер скрывает полный путь; результаты будут записаны в выбранную папку со структурой подпапок.'
        : 'Сначала укажите папку назначения кнопкой выше.'
      : desktopApp
        ? 'ZIP сохраняется в системную папку «Загрузки».'
        : 'Браузер скачает ZIP согласно своим настройкам загрузки.';
  const wordPdfOnlyRequested = state.wordFiles.length > 0 && elements.wordPdfOption.checked && hasWordPdfEngine();
  const presentationPdfOnlyRequested = state.powerPointFiles.length > 0
    && elements.powerPointPdfOption.checked && canCreatePresentationPdf();
  const pdfOnlyMode = state.placements.length === 0 && (wordPdfOnlyRequested || presentationPdfOnlyRequested);
  const wordOutput = pdfOnlyMode
    ? 'Без размещения изображений создаются только выбранные PDF; копии DOCX не сохраняются.'
    : state.wordFiles.length
      ? !elements.keepDocxOption.checked
        ? elements.wordPdfOption.checked && hasWordPdfEngine() ? 'Word будет сохранён только в PDF.' : 'Копия Word отключена — включите PDF для Word.'
        : elements.wordPdfOption.checked && hasWordPdfEngine() ? 'Будут созданы DOCX и PDF.' : 'Будут созданы копии DOCX.'
      : 'Исходные документы не перезаписываются.';
  const destination = elements.directSaveOption.checked
    ? hasSelectedDirectory ? `Результаты будут сохранены в выбранную папку «${selectedName}».` : 'Выберите папку назначения для результатов.'
    : desktopApp
      ? 'Результат будет собран в ZIP-архив и сохранён в системную папку «Загрузки».'
      : 'Результат будет собран в ZIP-архив и скачан браузером.';
  const legacyDocNote = !pdfOnlyMode && state.wordFiles.some((file) => WORD_DOCX_CONVERSION_EXTENSIONS.includes(extensionOf(file)))
    ? docxConversionEngineLabel()
      ? `Файлы DOC/ODT преобразуются в DOCX через ${docxConversionEngineLabel()}.`
      : `Файлы DOC/ODT требуют установленный компонент выбранного движка «${pdfEngineChoiceLabel()}»; автоматического перехода нет.`
    : '';
  elements.outputNote.textContent = `${destination} ${wordOutput} ${legacyDocNote} Табличный CSV-журнал будет добавлен к результатам.`;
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
  if (state.processing || state.copyingFailedFiles) return;
  state.lastZipBlob = null;
  state.lastZipName = '';
  state.lastResult = null;
  state.failedFileCopies = [];
  state.pdfEditorItems = [];
  renderPdfEditorOptions();
  elements.resultsPanel.hidden = true;
  elements.downloadAgainButton.hidden = true;
  updateFailedFileCopyActions();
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
  const count = state.wordFiles.length + state.powerPointFiles.length;
  elements.fileSummary.hidden = !state.folderSelected;
  elements.docxCount.textContent = String(state.wordFiles.length);
  elements.pptCount.textContent = String(state.powerPointFiles.length);
  elements.folderName.textContent = state.rootName || (count ? 'Выбрана папка' : 'Выберите папку');
  elements.folderName.title = state.rootName || '';
  if (count) {
    const officeConversionNote = state.wordFiles.some((file) => WORD_DOCX_CONVERSION_EXTENSIONS.includes(extensionOf(file)))
      ? ` · DOC/ODT → DOCX: ${docxConversionEngineLabel() || `нужен выбранный движок «${pdfEngineChoiceLabel()}»`}`
      : '';
    elements.folderHint.textContent = `${count} поддерживаемых файлов · все подпапки${officeConversionNote}`;
  } else if (state.folderSelected) {
    elements.folderHint.textContent = 'Поддерживаемые DOC, DOCX, ODT и презентации не найдены';
  } else {
    elements.folderHint.textContent = 'DOC/DOCX/ODT и PPT/PPTX/ODP, включая подпапки';
  }

  const allFiles = [...state.wordFiles, ...state.powerPointFiles].sort((a, b) => relativePath(a).localeCompare(relativePath(b), 'ru'));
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
  updateMarkOfWebControls();
}

function updateMarkOfWebControls() {
  const available = state.folderSelected
    && state.sourceFiles.length > 0
    && isLocalAppOrigin()
    && state.capabilities.markOfWebUnblock;
  elements.motwControls.hidden = !available;
  elements.unblockOfficeFilesButton.disabled = state.processing || state.copyingFailedFiles || state.markOfWebChecking;
  elements.unblockOfficeFilesButton.textContent = state.markOfWebChecking
    ? 'Проверяем…'
    : state.sourceFolderPath ? 'Проверить и разблокировать' : 'Проверить и разблокировать…';
  elements.unblockOfficeFilesButton.title = state.sourceFolderPath
    ? state.sourceFolderPath
    : 'Windows попросит указать исходную папку, так как браузер не передал её полный путь.';
  elements.unblockOfficeFilesFolderHint.textContent = state.sourceFolderPath
    ? state.sourceFolderPath
    : desktopApp
      ? 'Путь к выбранной папке не получен; потребуется выбрать её в системном окне.'
      : 'Браузер скрывает полный путь, поэтому Windows попросит выбрать исходную папку.';
  elements.unblockOfficeFilesStatus.hidden = !state.markOfWebStatus;
  elements.unblockOfficeFilesStatus.textContent = state.markOfWebStatus;
  elements.unblockOfficeFilesStatus.dataset.error = String(state.markOfWebStatusError);
}

function renderSampleSelect() {
  elements.sampleSelect.replaceChildren();
  if (state.wordFiles.length === 0) {
    const option = document.createElement('option');
    option.textContent = state.sourceFiles.length ? 'Нет Word/Writer-документов для предпросмотра' : 'Сначала выберите папку';
    option.value = '';
    elements.sampleSelect.appendChild(option);
    elements.sampleSelect.disabled = true;
    return;
  }

  state.wordFiles.forEach((file, index) => {
    const option = document.createElement('option');
    option.value = String(index);
    option.textContent = relativePath(file);
    option.title = relativePath(file);
    elements.sampleSelect.appendChild(option);
  });
  elements.sampleSelect.disabled = false;
  const selectedIndex = state.wordFiles.indexOf(state.sampleFile);
  elements.sampleSelect.value = String(Math.max(0, selectedIndex));
}

function updatePdfOptions() {
  const libreOfficeAvailable = isPdfEngineAvailable('libreoffice');
  const wordAvailable = isPdfEngineAvailable('word');
  const powerPointAvailable = isPdfEngineAvailable('powerpoint');
  const officeAvailable = wordAvailable || powerPointAvailable;
  const selectedWordPdfAvailable = hasWordPdfEngine();
  const selectedDocxConverterAvailable = Boolean(docxConversionEngineLabel());
  const presentationPdfAvailable = canCreatePresentationPdf();
  const presentationEngine = state.pdfEngine === 'word'
    ? 'Microsoft PowerPoint'
    : state.pdfEngine === 'libreoffice' ? 'LibreOffice' : null;
  const local = isLocalAppOrigin();
  const libreOfficeChoice = elements.pdfEngineSelect.querySelector('option[value="libreoffice"]');
  const wordChoice = elements.pdfEngineSelect.querySelector('option[value="word"]');
  libreOfficeChoice.disabled = !libreOfficeAvailable;
  libreOfficeChoice.textContent = libreOfficeAvailable ? 'LibreOffice' : 'LibreOffice — не найден';
  wordChoice.disabled = !officeAvailable;
  wordChoice.textContent = !officeAvailable
    ? 'Microsoft Office — не найден'
    : wordAvailable && powerPointAvailable ? 'Microsoft Office' : 'Microsoft Office — частично доступен';
  elements.pdfEngineSelect.value = state.pdfEngine || '';
  elements.pdfEngineSelect.disabled = state.processing || state.copyingFailedFiles || state.capabilitiesLoading
    || (!libreOfficeAvailable && !officeAvailable);
  elements.wordPdfOption.disabled = !selectedWordPdfAvailable || state.processing || state.copyingFailedFiles || state.capabilitiesLoading;
  elements.powerPointPdfOption.disabled = !presentationPdfAvailable || state.processing || state.copyingFailedFiles || state.capabilitiesLoading;
  elements.keepDocxOption.disabled = state.processing || state.copyingFailedFiles;
  elements.cellFallbackOption.disabled = state.processing || state.copyingFailedFiles;

  let engineNotice = '';
  if (state.capabilitiesLoading) {
    engineNotice = 'Проверяем наличие LibreOffice, Microsoft Word и Microsoft PowerPoint на компьютере, где запущено приложение…';
  } else if (!state.capabilities.apiAvailable) {
    engineNotice = state.capabilities.hint || 'Не удалось проверить локальный API конвертации.';
  } else if (!state.pdfEngine && (libreOfficeAvailable || officeAvailable)) {
    engineNotice = 'Выберите движок вручную. Автоматический выбор и переход на другой пакет программ не выполняются.';
  } else if (!state.pdfEngine && !libreOfficeAvailable && !officeAvailable) {
    engineNotice = state.capabilities.hint || 'Не найдены LibreOffice, Microsoft Word и Microsoft PowerPoint.';
  } else if (state.pdfEngine === 'libreoffice' && !libreOfficeAvailable) {
    engineNotice = 'Выбран LibreOffice, но он не найден. Автоматического перехода на Microsoft Office нет: установите LibreOffice или вручную выберите Office.';
  } else if (state.pdfEngine === 'word' && !wordAvailable) {
    engineNotice = 'Выбран Microsoft Office, но Microsoft Word не найден. DOC/ODT-конвертация и PDF документов недоступны; LibreOffice не будет использоваться.';
    if (!powerPointAvailable) engineNotice += ' Microsoft PowerPoint также не найден.';
  } else if (state.pdfEngine === 'word' && !powerPointAvailable) {
    engineNotice = 'Выбран Microsoft Office. Word доступен, но для PDF презентаций нужен Microsoft PowerPoint; LibreOffice не будет использоваться.';
  } else if (!local) {
    engineNotice = 'В удалённом браузере доступен структурный DOCX-предпросмотр. Для PDF-предпросмотра именно через выбранный Word/LibreOffice запустите приложение локально; DOC/ODT-конвертация также требует локального запуска.';
  }
  elements.libreOfficeNotice.hidden = !engineNotice;
  elements.libreOfficeNoticeText.textContent = engineNotice;

  const selectedEngineName = pdfEngineChoiceLabel();
  const selectedDocxEngineName = docxConversionEngineLabel();
  elements.wordPdfNote.textContent = selectedWordPdfAvailable
    ? `${pdfEngineLabel()}; до ${MAX_PDF_BATCH_FILES} файлов за пакет`
    : state.pdfEngine
      ? `${pdfEngineLabel()} не найден — PDF документов недоступен`
      : 'Выберите движок для PDF документов';
  elements.cellFallbackNote.textContent = selectedWordPdfAvailable
    ? local
      ? `Все изображения — по координатам страницы; PDF создаётся через ${pdfEngineLabel()}`
      : 'Все изображения — по координатам страницы; PDF создаётся только при явно включённом экспорте через выбранный движок'
    : state.pdfEngine
      ? `Все изображения — по координатам страницы; PDF через выбранный движок «${selectedEngineName}» недоступен`
      : 'Все изображения — по координатам страницы; для PDF сначала выберите движок';
  elements.powerPointPdfNote.textContent = presentationPdfAvailable
    ? `PDF через ${presentationEngine}; до ${MAX_PDF_BATCH_FILES} файлов за пакет, лимит ${OFFICE_CONVERSION_TIMEOUT_MINUTES} мин.`
    : state.pdfEngine === 'word'
      ? 'Для PDF презентаций в режиме Microsoft Office нужен PowerPoint; LibreOffice не используется'
      : state.pdfEngine === 'libreoffice'
        ? 'Для PDF презентаций в режиме LibreOffice нужен установленный LibreOffice'
        : 'Выберите движок для PDF презентаций';
  elements.wordPdfOption.title = selectedWordPdfAvailable
    ? `Создать PDF-копию обработанного документа через ${pdfEngineLabel()}`
    : state.pdfEngine
      ? `Выбранный движок «${selectedEngineName}» недоступен для PDF документов`
      : 'Перед PDF-конвертацией выберите LibreOffice или Microsoft Office';
  elements.powerPointPdfOption.title = presentationPdfAvailable
    ? `Создать PDF через ${presentationEngine}. Лимит пакета — ${OFFICE_CONVERSION_TIMEOUT_MINUTES} мин.; недостающие файлы после тайм-аута повторяются по одному до ${OFFICE_SINGLE_FILE_RETRY_TIMEOUT_MINUTES} мин.`
    : state.pdfEngine === 'word'
      ? 'Установите Microsoft PowerPoint или выберите другой движок вручную; автоматического переключения нет'
      : state.pdfEngine === 'libreoffice'
        ? 'Установите LibreOffice или выберите Microsoft Office вручную; автоматического переключения нет'
        : 'Перед PDF-конвертацией выберите LibreOffice или Microsoft Office';
  if (selectedDocxConverterAvailable && state.wordFiles.some((file) => WORD_DOCX_CONVERSION_EXTENSIONS.includes(extensionOf(file)))) {
    elements.pdfEngineSelect.title = `Выбранный движок для DOC/ODT → DOCX: ${selectedDocxEngineName}`;
  } else {
    elements.pdfEngineSelect.title = state.pdfEngine
      ? `Выбранный движок для DOC/ODT → DOCX и PDF-экспорта: ${selectedEngineName}`
      : 'Для конвертации DOC/ODT и PDF-экспорта выберите LibreOffice или Microsoft Office';
  }
  elements.refreshPdfButton.disabled = state.capabilitiesLoading || state.processing || state.copyingFailedFiles;
  elements.refreshPdfButton.textContent = state.capabilitiesLoading ? 'Проверяем…' : 'Проверить снова';
  updateDirectSaveOption();
  updateProcessButton();
}

async function loadCapabilities({ refresh = false } = {}) {
  if (state.capabilitiesLoading) return;
  const previousPreviewAvailable = Boolean(state.capabilities.apiAvailable && state.pdfEngine && isPdfEngineAvailable(state.pdfEngine));
  state.capabilitiesLoading = true;
  updatePdfOptions();
  try {
    const endpoint = refresh ? '/api/capabilities?refresh=1' : '/api/capabilities';
    const response = await fetch(endpoint, { cache: 'no-store' });
    if (!response.ok) throw new Error('PDF API недоступен');
    const result = await response.json();
    const pdfEngines = {
      libreoffice: Boolean(result.pdfEngines?.libreoffice ?? result.pdfExport),
      word: Boolean(result.pdfEngines?.word),
      powerpoint: Boolean(result.pdfEngines?.powerpoint),
    };
    const docxEngines = {
      libreoffice: Boolean(result.docxEngines?.libreoffice ?? (result.docxConversion && pdfEngines.libreoffice)),
      word: Boolean(result.docxEngines?.word ?? (result.docxConversion && pdfEngines.word)),
    };
    const engineChoices = {
      libreoffice: Boolean(result.engineChoices?.libreoffice ?? pdfEngines.libreoffice),
      office: Boolean(result.engineChoices?.office ?? (pdfEngines.word || pdfEngines.powerpoint)),
    };
    state.capabilities = {
      apiAvailable: true,
      pdfExport: pdfEngines.libreoffice,
      presentationPdf: Boolean(result.presentationPdf ?? (pdfEngines.libreoffice || pdfEngines.powerpoint)),
      docxConversion: Boolean(result.docxConversion),
      docxEngines,
      pdfEngines,
      engineChoices,
      markOfWebUnblock: Boolean(result.markOfWebUnblock),
      hint: result.hint || null,
    };
  } catch (error) {
    state.capabilities = {
      apiAvailable: false,
      pdfExport: false,
      presentationPdf: false,
      docxConversion: false,
      docxEngines: { libreoffice: false, word: false },
      pdfEngines: { libreoffice: false, word: false, powerpoint: false },
      engineChoices: { libreoffice: false, office: false },
      markOfWebUnblock: false,
      hint: `Не удалось проверить PDF API: ${error.message || 'сервер приложения недоступен.'}`,
    };
  } finally {
    state.capabilitiesLoading = false;
    updatePdfOptions();
    updateMarkOfWebControls();
  }
  const previewAvailabilityChanged = previousPreviewAvailable
    !== Boolean(state.capabilities.apiAvailable && state.pdfEngine && isPdfEngineAvailable(state.pdfEngine));
  if (isLocalAppOrigin() && previewAvailabilityChanged && state.sampleFile && !state.previewLoading) {
    void loadPreview(state.sampleFile);
  }
}

function updateProcessButton() {
  const hasWordFiles = state.wordFiles.length > 0;
  const sourceConversionFiles = state.wordFiles.filter((file) => WORD_DOCX_CONVERSION_EXTENSIONS.includes(extensionOf(file)));
  const canConvertWordSources = isLocalAppOrigin() && Boolean(docxConversionEngineLabel());
  const selectedSourceConverter = pdfEngineChoiceLabel();
  const canMakeWordPdf = elements.wordPdfOption.checked && hasWordPdfEngine();
  const canMakePowerPointPdf = state.powerPointFiles.length > 0 && elements.powerPointPdfOption.checked && canCreatePresentationPdf();
  const conditionalPlacements = state.placements.filter(isConditionalPlacement);
  const hasInvalidConditionalRules = conditionalPlacements.some((placement) => !areConditionalRulesValid(placement));
  const hasMissingPlacementAsset = state.placements.some((placement) => {
    if (!state.assets.some((asset) => asset.id === placement.assetId)) return true;
    if (!isConditionalPlacement(placement)) return false;
    const rules = Array.isArray(placement.condition?.rules) ? placement.condition.rules : [];
    return rules.some((rule) => !state.assets.some((asset) => asset.id === rule.assetId));
  });
  const needsConditionCell = conditionalPlacements.some((placement) => !placement.conditionCellAnchor);
  const hasWordPlacement = Boolean(state.placements.length > 0 && state.assets.length > 0 && state.sampleFile && state.wordAnalysis
    && !hasInvalidConditionalRules && !hasMissingPlacementAsset && !needsConditionCell
    && state.placements.every((placement) => placement.cellAnchor || placement.pageIndex < state.wordAnalysis.pageCount));
  const plan = buildProcessingPlan({
    wordFiles: state.wordFiles,
    powerPointFiles: state.powerPointFiles,
    hasPlacements: state.placements.length > 0,
    hasValidPlacement: hasWordPlacement,
    keepDocxCopy: elements.keepDocxOption.checked,
    wordPdfSelected: elements.wordPdfOption.checked,
    wordPdfAvailable: hasWordPdfEngine(),
    powerPointPdfSelected: elements.powerPointPdfOption.checked,
    powerPointPdfAvailable: canCreatePresentationPdf(),
  });
  const pdfOnlyRunSelected = plan.conversionOnly && plan.canProcess;
  elements.keepDocxOption.disabled = state.processing || state.copyingFailedFiles || pdfOnlyRunSelected;
  const keepDocxNote = elements.keepDocxOption.closest('.option-row')?.querySelector('.option-copy small');
  if (keepDocxNote) {
    keepDocxNote.textContent = pdfOnlyRunSelected
      ? 'Без размещения изображений сохраняются только выбранные PDF'
      : 'Отключите, чтобы оставить только PDF';
  }
  const relevantSourceConversionFiles = plan.conversionOnly
    ? plan.wordFilesToProcess.filter((file) => WORD_DOCX_CONVERSION_EXTENSIONS.includes(extensionOf(file)))
    : sourceConversionFiles;
  const hasDestination = !elements.directSaveOption.checked || hasSelectedOutputDirectory();
  const canProcess = plan.canProcess && hasDestination;
  elements.processButton.disabled = state.processing || state.copyingFailedFiles || state.markOfWebChecking || state.conditionValuesScanRunning || !canProcess;

  if (state.copyingFailedFiles) {
    elements.processButtonText.textContent = 'Копирование файлов…';
    elements.processButtonArrow.hidden = true;
    elements.processSpinner.hidden = false;
    elements.runHint.textContent = 'Подождите, пока копии исходных файлов будут записаны в выбранную папку.';
    return;
  }
  if (state.processing) {
    elements.processButtonText.textContent = 'Обработка…';
    elements.processButtonArrow.hidden = true;
    elements.processSpinner.hidden = false;
    elements.runHint.textContent = elements.directSaveOption.checked
      ? 'Подождите, пока файлы будут обработаны и записаны в выбранную папку.'
      : 'Подождите, пока документы будут обработаны и собраны в архив.';
    return;
  }
  elements.processButtonText.textContent = plan.conversionOnly && plan.canProcess
    ? 'Преобразовать в PDF'
    : state.lastZipBlob ? 'Собрать результат ещё раз' : 'Обработать документы';
  elements.processButtonArrow.hidden = false;
  elements.processSpinner.hidden = true;

  if (state.lastResult) {
    if (state.lastResult.stopped) {
      elements.runHint.textContent = `Обработка остановлена; сохранено файлов: ${state.lastResult.outputCount || 0}.`;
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

  if (plan.canProcess && elements.directSaveOption.checked && !hasSelectedOutputDirectory()) {
    elements.runHint.textContent = 'Выберите диск и папку назначения с помощью кнопки «Выбрать диск и папку…».';
    return;
  }

  if (relevantSourceConversionFiles.length && !canConvertWordSources && relevantSourceConversionFiles.length === (plan.conversionOnly ? plan.wordFilesToProcess.length : state.wordFiles.length)) {
    elements.runHint.textContent = !isLocalAppOrigin()
      ? 'DOC и ODT преобразуются только локально выбранным движком. Запустите приложение через Start.bat на компьютере, где он установлен.'
      : !state.pdfEngine
        ? 'Для DOC/ODT → DOCX выберите движок LibreOffice или Microsoft Office. Автоматический выбор отсутствует.'
        : `Для DOC/ODT выбран движок «${selectedSourceConverter}», но его компонент не найден. Установите его или вручную выберите доступный движок; автоматического перехода нет.`;
  } else if (relevantSourceConversionFiles.length && !canConvertWordSources) {
    elements.runHint.textContent = !isLocalAppOrigin()
      ? 'В пакете есть DOC/ODT: для их преобразования запустите приложение локально через Start.bat; DOCX можно обработать здесь.'
      : !state.pdfEngine
        ? 'В пакете есть DOC/ODT: выберите движок LibreOffice или Microsoft Office; DOCX можно обработать и без выбора конвертера.'
        : `В пакете есть DOC/ODT, но выбранный конвертер «${selectedSourceConverter}» недоступен — эти файлы будут отмечены ошибкой; DOCX можно обработать.`;
  } else if (plan.conversionOnly && plan.canProcess) {
    const outputs = [];
    if (plan.wordFilesToProcess.length) outputs.push(`документы: ${plan.wordFilesToProcess.length}`);
    if (plan.powerPointFilesToProcess.length) outputs.push(`презентации: ${plan.powerPointFilesToProcess.length}`);
    elements.runHint.textContent = `Будут созданы PDF без вставки изображений (${outputs.join(', ')}).`;
  } else if (plan.conversionOnly && state.sourceFiles.length) {
    elements.runHint.textContent = state.wordFiles.length
      ? 'Без вставки изображений включите «PDF для документов Word» и/или «PDF для презентаций».'
      : state.powerPointFiles.length
        ? 'Включите «PDF для презентаций», чтобы преобразовать выбранные файлы.'
        : 'В выбранной папке нет поддерживаемых файлов для PDF.';
  } else if (hasWordFiles && !state.assets.length) {
    elements.runHint.textContent = 'Добавьте PNG или JPG, затем перетащите изображение на образец.';
  } else if (hasWordFiles && !state.placements.length) {
    elements.runHint.textContent = 'Разместите хотя бы одно изображение на странице образца.';
  } else if (hasWordFiles && hasMissingPlacementAsset) {
    elements.runHint.textContent = 'В позиции не найден выбранный файл. Проверьте файл по умолчанию и сопоставления фамилий.';
  } else if (hasWordFiles && hasInvalidConditionalRules) {
    elements.runHint.textContent = 'В настройках каждой позиции «По ФИО» добавьте минимум одну пару «фамилия → файл» и выберите файл по умолчанию.';
  } else if (hasWordFiles && needsConditionCell && state.wordAnalysis && !state.wordAnalysis.tables?.length) {
    elements.runHint.textContent = 'Для условной вставки нужна таблица с ФИО; в выбранном образце таблиц нет.';
  } else if (hasWordFiles && needsConditionCell && state.tableTargetMappingError && state.previewMode !== 'pdf') {
    elements.runHint.textContent = state.tableTargetMappingError;
  } else if (hasWordFiles && needsConditionCell) {
    elements.runHint.textContent = 'У каждой позиции «По ФИО» должен быть источник фамилии: для ячейки вставки справа он подставляется автоматически; если источника нет или нужна другая ячейка, выберите её вручную.';
  } else if (hasWordFiles && !elements.keepDocxOption.checked && !canMakeWordPdf) {
    elements.runHint.textContent = !state.pdfEngine
      ? 'Чтобы получить только PDF, выберите движок LibreOffice или Microsoft Office и включите «PDF для документов Word».'
      : 'Чтобы получить только PDF, включите «PDF для документов Word» и выберите доступный движок: LibreOffice или Microsoft Office.';
  } else if (hasWordFiles && elements.cellFallbackOption.checked && state.placements.some((placement) => placement.cellAnchor) && !hasWordPdfEngine()) {
    elements.runHint.textContent = !state.pdfEngine
      ? 'Для PDF при резервном размещении ячейки сначала выберите движок LibreOffice или Microsoft Office.'
      : 'Для PDF при резервном размещении ячейки нужен выбранный PDF-движок; без него файл будет отмечен в журнале.';
  } else if (hasWordFiles && elements.cellFallbackOption.checked && state.placements.some((placement) => placement.cellAnchor) && !isLocalAppOrigin() && !elements.wordPdfOption.checked) {
    elements.runHint.textContent = 'В удалённом превью PDF создаётся только при явном включении «PDF для документов Word».';
  } else if (hasWordFiles && state.placements.some((placement) => !placement.cellAnchor && placement.pageIndex >= (state.wordAnalysis?.pageCount || 1))) {
    elements.runHint.textContent = 'На выбранной странице нет сохранённого якоря в DOCX. Перейдите на доступную страницу или укажите ячейку таблицы.';
  } else if (hasWordFiles) {
    const outputs = [];
    if (elements.keepDocxOption.checked) outputs.push(`DOCX (${state.wordFiles.length})`);
    if (canMakeWordPdf) outputs.push(`PDF (${state.wordFiles.length})`);
    const conditionalFallbackPdf = !canMakeWordPdf
      && elements.cellFallbackOption.checked
      && state.placements.some((placement) => placement.cellAnchor)
      && hasWordPdfEngine()
      && isLocalAppOrigin();
    elements.runHint.textContent = `Будут созданы ${outputs.join(' и ')}.${conditionalFallbackPdf ? ' PDF также будет создан для документов, где ячейка не найдётся.' : ''}`;
  } else if (canMakePowerPointPdf) {
    elements.runHint.textContent = `Будут созданы PDF-копии презентаций: ${state.powerPointFiles.length}.`;
  } else if (state.powerPointFiles.length && !canCreatePresentationPdf()) {
    elements.runHint.textContent = !state.pdfEngine
      ? 'Для PDF презентаций сначала выберите LibreOffice или Microsoft Office.'
      : state.pdfEngine === 'word'
        ? 'Для PDF презентаций в режиме Microsoft Office нужен Microsoft PowerPoint; LibreOffice автоматически не запускается.'
        : 'Для PDF презентаций в режиме LibreOffice нужен установленный LibreOffice.';
  } else if (state.folderSelected) {
    elements.runHint.textContent = 'В выбранной папке нет поддерживаемых документов Word/Writer или презентаций.';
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
  updatePlaceImageButton();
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
  const removedPlacements = state.placements.filter((placement) => placement.assetId === assetId);
  for (const placement of removedPlacements) {
    state.placementSourceFiles.delete(placement.id);
    state.previewAssetByPlacement.delete(placement.id);
  }
  state.placements = state.placements.filter((placement) => placement.assetId !== assetId);
  for (const placement of state.placements) {
    if (Array.isArray(placement.condition?.rules)) {
      placement.condition.rules = placement.condition.rules.filter((rule) => rule.assetId !== assetId);
    }
    if (placement.condition?.assetAdjustments) delete placement.condition.assetAdjustments[assetId];
    if (state.previewAssetByPlacement.get(placement.id) === assetId) {
      state.previewAssetByPlacement.set(placement.id, placement.assetId);
    }
  }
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

function getSelectedConditionCellAnchor() {
  return getSelectedPlacement()?.conditionCellAnchor || null;
}

function selectPlacement(placementId) {
  const placement = state.placements.find((item) => item.id === placementId);
  if (!placement) return;
  state.selectedPlacementId = placement.id;
  if (placement.pageIndex !== state.pageIndex) {
    state.pageIndex = placement.pageIndex;
    if (state.previewMode === 'pdf') {
      void renderCurrentPdfPage(state.renderToken).catch((error) => showToast(error.message, 'error'));
    } else if (state.previewMode === 'docx') {
      state.docxPages.forEach((page, index) => { page.hidden = index !== state.pageIndex; });
      renderPlacementOverlays();
    }
    updatePreviewControls();
  }
  refreshPdfCellSelectionOverlay();
  refreshSelectionClasses();
  updatePlacementTools();
}

function getAsset(assetId) {
  return state.assets.find((asset) => asset.id === assetId) || null;
}

function isConditionTextUsable(value) {
  return /[\p{L}\p{N}]/u.test(String(value || ''));
}

function isConditionalPlacement(placement) {
  return placement?.mode === 'condition' || (!placement?.mode && Boolean(placement?.condition));
}

function areConditionalRulesValid(placement) {
  const rules = placement?.condition?.rules;
  return Array.isArray(rules) && rules.length > 0 && rules.every((rule) => (
    isConditionTextUsable(rule.matchText)
    && state.assets.some((asset) => asset.id === rule.assetId)
  ));
}

function pageElementForCurrentPage() {
  if (state.previewMode === 'docx') return state.docxPages[state.pageIndex] || null;
  return state.previewMode === 'pdf' ? state.pdfPaper : null;
}

function isCurrentPreviewPageReady() {
  if (state.previewLoading || state.pdfPreviewLoading || state.pdfPageRendering) return false;
  if (state.previewMode === 'docx') return Boolean(state.docxPages[state.pageIndex]);
  return state.previewMode === 'pdf' && Boolean(state.pdfDocument)
    && state.renderedPdfPageIndex === state.pageIndex;
}

function canPlaceOnCurrentPage() {
  return Boolean(state.wordAnalysis && state.pageIndex < state.wordAnalysis.pageCount);
}

function canPlaceAtCurrentTarget() {
  return Boolean(!state.cellSelectionMode && !state.conditionCellSelectionMode
    && state.wordAnalysis && (state.selectedCellAnchor || canPlaceOnCurrentPage()));
}

function updatePlaceImageButton() {
  elements.placeImageButton.disabled = state.processing || state.copyingFailedFiles
    || !isCurrentPreviewPageReady() || !state.activeAssetId || !state.sampleFile
    || !state.wordAnalysis || !canPlaceAtCurrentTarget();
}

function cellAnchorKey(anchor) {
  return `${anchor.tableIndex}:${anchor.rowIndex}:${anchor.cellIndex}`;
}

function makeConditionCellAnchor(tableIndex, rowIndex, cellIndex, source = 'explicit') {
  const cell = state.wordAnalysis?.tables?.[tableIndex]?.rows?.[rowIndex]?.cells?.[cellIndex];
  if (!cell) return null;
  const sampleText = getTableCellText(cell, state.wordAnalysis.wordNs).replace(/\s+/g, ' ').trim();
  return { tableIndex, rowIndex, cellIndex, source, sampleText };
}

function defaultConditionCellAnchorForTarget(targetAnchor) {
  return getRightCellConditionAnchor(targetAnchor, state.wordAnalysis?.tables, state.wordAnalysis?.wordNs);
}

function resetPdfCellGuide() {
  state.pdfCellGuideLoad?.controller?.abort();
  const guideDocument = state.pdfCellGuide?.document || null;
  state.pdfCellGuide = null;
  state.pdfCellGuideLoad = null;
  if (guideDocument) {
    try {
      const destroyPromise = guideDocument.destroy();
      if (destroyPromise?.catch) void destroyPromise.catch(() => {});
    } catch {
      // Releasing a stale PDF.js document must not block preview cleanup.
    }
  }
}

function removePdfCellSelectionOverlay() {
  state.pdfCellSelectionOverlay?.remove();
  state.pdfCellSelectionOverlay = null;
}

function refreshCellAnchorClasses() {
  const mounts = [elements.docxPreviewMount, state.pdfCellSelectionOverlay].filter(Boolean);
  const conditionCellAnchor = getSelectedConditionCellAnchor();
  for (const mount of mounts) {
    mount.classList.toggle('cell-anchor-mode', state.cellSelectionMode);
    mount.classList.toggle('condition-cell-mode', state.conditionCellSelectionMode);
    for (const cell of mount.querySelectorAll('.cell-anchor-target')) {
      const key = cell.dataset.cellAnchorKey;
      const matchesAnchor = state.selectedCellAnchor && key === cellAnchorKey(state.selectedCellAnchor);
      const matchesCondition = conditionCellAnchor && key === cellAnchorKey(conditionCellAnchor);
      cell.classList.toggle('cell-anchor-selected', Boolean(matchesAnchor));
      cell.classList.toggle('condition-cell-selected', Boolean(matchesCondition));
    }
  }
}

function updateTableAnchorControls() {
  const hasTables = Boolean(state.sampleFile && state.wordAnalysis?.tables?.length);
  const activeTableMappingError = state.previewMode === 'pdf' ? null : state.tableTargetMappingError;
  elements.tableAnchorPreviewNote.hidden = !(hasTables && state.previewMode === 'pdf'
    && (state.cellSelectionMode || state.conditionCellSelectionMode));
  const selectedPlacement = getSelectedPlacement();
  const hasSelectedConditionalPlacement = isConditionalPlacement(selectedPlacement);
  const conditionCellAnchor = selectedPlacement?.conditionCellAnchor || null;
  elements.tableAnchorControls.hidden = !hasTables;
  elements.conditionCellControls.hidden = !hasSelectedConditionalPlacement;
  if (!hasTables) {
    updatePlaceImageButton();
    return;
  }

  elements.tableAnchorButton.disabled = state.processing || state.copyingFailedFiles || state.cellSelectionPreparing
    || !isCurrentPreviewPageReady() || Boolean(activeTableMappingError);
  elements.tableAnchorButton.setAttribute('aria-pressed', String(state.cellSelectionMode));
  elements.tableAnchorButton.textContent = state.cellSelectionPreparing
    ? 'Подготовка сетки…'
    : state.cellSelectionMode
      ? 'Отменить выбор'
      : state.selectedCellAnchor ? 'Выбрать другую' : 'Выбрать ячейку';
  elements.tableAnchorButton.title = 'Пунктирные границы ячеек рассчитаны по PDF, созданному выбранным движком.';

  const status = activeTableMappingError
    ? activeTableMappingError
    : state.cellSelectionPreparing
      ? 'Сверяем ячейки с PDF выбранного движка…'
      : state.cellSelectionMode
        ? 'Нажмите нужную ячейку на листе'
        : state.selectedCellAnchor
          ? `Таблица ${state.selectedCellAnchor.tableIndex + 1} · строка ${state.selectedCellAnchor.rowIndex + 1} · ячейка ${state.selectedCellAnchor.cellIndex + 1}`
          : '';
  elements.tableAnchorStatus.hidden = !status;
  elements.tableAnchorStatus.textContent = status;
  elements.tableAnchorStatus.dataset.error = String(Boolean(activeTableMappingError));
  elements.clearTableAnchorButton.hidden = !state.selectedCellAnchor;
  elements.clearTableAnchorButton.disabled = state.processing || state.copyingFailedFiles;

  elements.conditionCellButton.disabled = state.processing || state.copyingFailedFiles || state.cellSelectionPreparing
    || !isCurrentPreviewPageReady() || Boolean(activeTableMappingError) || !hasSelectedConditionalPlacement;
  elements.conditionCellButton.setAttribute('aria-pressed', String(state.conditionCellSelectionMode));
  elements.conditionCellButton.title = selectedPlacement?.cellAnchor
    ? 'Для вставки в ячейку источник ФИО по умолчанию — соседняя справа. Нажмите, чтобы выбрать другую.'
    : 'Выберите ячейку, из которой брать фамилию для этой позиции.';
  elements.conditionCellButton.textContent = state.conditionCellSelectionMode
    ? 'Отменить выбор'
    : conditionCellAnchor ? 'Выбрать другую' : 'Выбрать ячейку ФИО';
  const conditionStatus = state.conditionCellSelectionMode
    ? 'Нажмите ячейку с фамилией для этой позиции'
    : conditionCellAnchor
      ? `Т${conditionCellAnchor.tableIndex + 1} · стр. ${conditionCellAnchor.rowIndex + 1} · яч. ${conditionCellAnchor.cellIndex + 1}${conditionCellAnchor.source === 'right' ? ' · справа' : conditionCellAnchor.source === 'explicit' ? ' · выбрана вручную' : ''}${conditionCellAnchor.sampleText ? ` · ${conditionCellAnchor.sampleText}` : ''}`
      : selectedPlacement?.cellAnchor
        ? 'ячейка справа не найдена; укажите источник вручную'
        : 'не выбрана';
  elements.conditionCellStatus.textContent = conditionStatus;
  elements.conditionCellStatus.title = conditionStatus;
  elements.clearConditionCellButton.hidden = !conditionCellAnchor || conditionCellAnchor.source !== 'explicit';
  elements.clearConditionCellButton.disabled = state.processing || state.copyingFailedFiles;
  refreshCellAnchorClasses();
  updatePlaceImageButton();
}

function isVisibleRenderedBorder(computed, side) {
  const style = computed[`border${side}Style`];
  const width = Number.parseFloat(computed[`border${side}Width`]);
  const color = String(computed[`border${side}Color`] || '').trim().toLowerCase();
  if (!style || style === 'none' || style === 'hidden' || !Number.isFinite(width) || width <= 0 || !color || color === 'transparent') return false;
  const slashAlpha = color.match(/\/\s*([\d.]+)%?\s*\)$/);
  if (slashAlpha && Number(slashAlpha[1]) === 0) return false;
  const rgbaAlpha = color.match(/^rgba\([^)]*,\s*([\d.]+)\s*\)$/);
  return !(rgbaAlpha && Number(rgbaAlpha[1]) === 0);
}

function getVisibleRenderedBorders(element) {
  if (!element) return { top: false, right: false, bottom: false, left: false };
  const computed = getComputedStyle(element);
  return Object.fromEntries(['top', 'right', 'bottom', 'left'].map((side) => [side, isVisibleRenderedBorder(computed, side)]));
}

function boundaryCoordinate(rect, side) {
  return side === 'top' ? rect.top
    : side === 'right' ? rect.right
      : side === 'bottom' ? rect.bottom
        : rect.left;
}

function cellSharesVisibleNeighborBorder(entry, side, edgeIndex, tableRect, tableBorders) {
  const tolerance = 1.5;
  if (entry.borders[side]) return true;
  const oppositeSide = side === 'top' ? 'bottom'
    : side === 'right' ? 'left'
      : side === 'bottom' ? 'top' : 'right';
  const coordinate = boundaryCoordinate(entry.rect, side);
  const bucketIndex = edgeIndex[oppositeSide];
  const bucketNumber = Math.round(coordinate / tolerance);
  const overlaps = (startA, endA, startB, endB) => Math.min(endA, endB) - Math.max(startA, startB) > tolerance;
  for (let key = bucketNumber - 1; key <= bucketNumber + 1; key += 1) {
    for (const neighbor of bucketIndex.get(key) || []) {
      if (neighbor.cell === entry.cell || !neighbor.borders[oppositeSide]
        || Math.abs(boundaryCoordinate(neighbor.rect, oppositeSide) - coordinate) > tolerance) continue;
      const aligned = side === 'top' || side === 'bottom'
        ? overlaps(entry.rect.left, entry.rect.right, neighbor.rect.left, neighbor.rect.right)
        : overlaps(entry.rect.top, entry.rect.bottom, neighbor.rect.top, neighbor.rect.bottom);
      if (aligned) return true;
    }
  }

  const tableSide = side === 'top' ? Math.abs(entry.rect.top - tableRect.top) <= tolerance
    : side === 'bottom' ? Math.abs(entry.rect.bottom - tableRect.bottom) <= tolerance
      : side === 'left' ? Math.abs(entry.rect.left - tableRect.left) <= tolerance
        : Math.abs(entry.rect.right - tableRect.right) <= tolerance;
  if (tableSide && tableBorders[side]) return true;
  const row = entry.row;
  if (!row) return false;
  const rowEdge = boundaryCoordinate(row.rect, side);
  return row.borders[side] && Math.abs(boundaryCoordinate(entry.rect, side) - rowEdge) <= tolerance;
}

function markMissingCellBoundaryGuides(table) {
  const cells = Array.from(table.querySelectorAll('td, th')).filter((cell) => cell.closest('table') === table);
  const rowMetrics = new Map();
  const entries = cells.map((cell) => {
    const rowElement = cell.closest('tr');
    let row = null;
    if (rowElement) {
      row = rowMetrics.get(rowElement);
      if (!row) {
        row = { rect: rowElement.getBoundingClientRect(), borders: getVisibleRenderedBorders(rowElement) };
        rowMetrics.set(rowElement, row);
      }
    }
    return {
      cell,
      rect: cell.getBoundingClientRect(),
      borders: getVisibleRenderedBorders(cell),
      row,
    };
  });
  const edgeIndex = { top: new Map(), right: new Map(), bottom: new Map(), left: new Map() };
  const tolerance = 1.5;
  for (const entry of entries) {
    for (const side of ['top', 'right', 'bottom', 'left']) {
      const key = Math.round(boundaryCoordinate(entry.rect, side) / tolerance);
      const bucket = edgeIndex[side].get(key) || [];
      bucket.push(entry);
      edgeIndex[side].set(key, bucket);
    }
  }
  const tableRect = table.getBoundingClientRect();
  const tableBorders = getVisibleRenderedBorders(table);
  for (const entry of entries) {
    const { cell } = entry;
    if (!cell.classList.contains('cell-anchor-target')) continue;
    const missing = ['top', 'right', 'bottom', 'left']
      .filter((side) => !cellSharesVisibleNeighborBorder(entry, side, edgeIndex, tableRect, tableBorders));
    cell.classList.toggle('cell-boundary-guides', missing.length > 0);
    for (const side of ['top', 'right', 'bottom', 'left']) {
      cell.dataset[`guide${side[0].toUpperCase()}${side.slice(1)}`] = String(missing.includes(side));
    }
  }
}

function clearCellBoundaryGuides(cell) {
  cell.classList.remove('cell-boundary-guides');
  for (const side of ['Top', 'Right', 'Bottom', 'Left']) delete cell.dataset[`guide${side}`];
}

function mapPreviewTableCells() {
  state.tableTargetMappingError = null;
  for (const cell of elements.docxPreviewMount.querySelectorAll('.cell-anchor-target')) {
    cell.classList.remove('cell-anchor-target', 'cell-anchor-selected', 'condition-cell-selected');
    delete cell.dataset.cellAnchorKey;
    clearCellBoundaryGuides(cell);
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
    previewTable.dataset.tableIndex = String(tableIndex);
    // docx-preview emits auto layout for fixed OOXML tables; keep the source grid widths in the overlay.
    if (sourceTable.layout === 'fixed') previewTable.style.tableLayout = 'fixed';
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
          if ((!state.cellSelectionMode && !state.conditionCellSelectionMode) || state.processing || state.copyingFailedFiles) return;
          event.preventDefault();
          event.stopPropagation();
          const selection = { tableIndex, rowIndex, cellIndex, sourceCell };
          if (state.conditionCellSelectionMode) chooseConditionCell(selection);
          else chooseTableCell(selection, target, state.docxPages.find((page) => page.contains(target)));
        });
      });
      if (state.tableTargetMappingError) break;
    }
    if (state.tableTargetMappingError) break;
    markMissingCellBoundaryGuides(previewTable);
  }

  if (state.tableTargetMappingError) {
    for (const cell of elements.docxPreviewMount.querySelectorAll('.cell-anchor-target')) {
      cell.classList.remove('cell-anchor-target', 'cell-anchor-selected', 'condition-cell-selected');
      delete cell.dataset.cellAnchorKey;
      clearCellBoundaryGuides(cell);
    }
  }
  updateTableAnchorControls();
}

function getTextRangeBounds(element) {
  const range = document.createRange();
  range.selectNodeContents(element);
  const rectangles = Array.from(range.getClientRects()).filter((rect) => rect.width > 0 && rect.height > 0);
  if (rectangles.length === 0) {
    const rect = element.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0
      ? { left: rect.left, top: rect.top, right: rect.right, bottom: rect.bottom }
      : null;
  }
  return {
    left: Math.min(...rectangles.map((rect) => rect.left)),
    top: Math.min(...rectangles.map((rect) => rect.top)),
    right: Math.max(...rectangles.map((rect) => rect.right)),
    bottom: Math.max(...rectangles.map((rect) => rect.bottom)),
  };
}

function isCurrentPdfCellGuideLoad(load) {
  return state.pdfCellGuideLoad === load
    && !load.controller.signal.aborted
    && state.renderToken === load.renderToken
    && state.previewEditableFile === load.file
    && state.pdfEngine === load.engine
    && state.pdfDocument === load.sourceDocument
    && state.previewMode === 'pdf';
}

async function ensurePdfCellGuideReady() {
  const file = state.previewEditableFile;
  const engine = state.pdfEngine;
  const sourceDocument = state.pdfDocument;
  if (state.previewMode !== 'pdf' || !sourceDocument || !file || !engine) {
    throw new Error('Сначала подготовьте PDF предпросмотр выбранным движком.');
  }
  if (state.pdfCellGuide?.file === file && state.pdfCellGuide.engine === engine
    && state.pdfCellGuide.sourceDocument === sourceDocument) return state.pdfCellGuide;
  if (state.pdfCellGuideLoad?.file === file && state.pdfCellGuideLoad.engine === engine
    && state.pdfCellGuideLoad.sourceDocument === sourceDocument) return state.pdfCellGuideLoad.promise;

  resetPdfCellGuide();
  const load = {
    file,
    engine,
    sourceDocument,
    renderToken: state.renderToken,
    controller: new AbortController(),
    promise: null,
  };
  state.pdfCellGuideLoad = load;
  load.promise = (async () => {
    let guideDocument = null;
    let timeout = null;
    const startedAt = performance.now();
    const diagnosticId = createOfficeDiagnosticId('cell-guide');
    try {
      const guideSource = await createCellGuideDocx(await file.arrayBuffer());
      if (!isCurrentPdfCellGuideLoad(load)) return null;
      logOfficeDiagnostic(diagnosticId, `client=preview stage=cell-guide-docx-ready engine=${engine} cells=${guideSource.manifest.cells.length}`);
      timeout = setTimeout(() => load.controller.abort(Object.assign(
        new Error(`Карта ячеек не подготовлена за ${PREVIEW_PDF_TIMEOUT_MS / 1000} секунд.`),
        { name: 'TimeoutError' },
      )), PREVIEW_PDF_TIMEOUT_MS);
      const guideFilename = `${file.name.replace(/\.docx$/i, '') || 'document'}-cell-guide.docx`;
      const guidePdfBlob = await convertToPdf(guideSource.bytes, guideFilename, {
        signal: load.controller.signal,
        engine,
        diagnosticId,
      });
      if (timeout) clearTimeout(timeout);
      timeout = null;
      if (!isCurrentPdfCellGuideLoad(load)) return null;
      const guideBytes = new Uint8Array(await guidePdfBlob.arrayBuffer());
      guideDocument = await pdfjsLib.getDocument({ data: guideBytes }).promise;
      if (!isCurrentPdfCellGuideLoad(load)) {
        await guideDocument.destroy();
        guideDocument = null;
        return null;
      }
      if (guideDocument.numPages !== sourceDocument.numPages) {
        throw new Error(`PDF карты ячеек содержит ${guideDocument.numPages} страниц, а PDF предпросмотра — ${sourceDocument.numPages}.`);
      }
      const guide = {
        file,
        engine,
        sourceDocument,
        renderToken: load.renderToken,
        document: guideDocument,
        manifest: guideSource.manifest,
        pageMaps: new Map(),
        pageMapLoads: new Map(),
      };
      guideDocument = null;
      state.pdfCellGuide = guide;
      logOfficeDiagnostic(diagnosticId, `client=preview stage=cell-guide-pdf-ready elapsed_ms=${elapsedOfficeDiagnosticMs(startedAt)} page_count=${guide.document.numPages}`);
      return guide;
    } catch (error) {
      if (load.controller.signal.reason?.name === 'TimeoutError'
        && state.renderToken === load.renderToken
        && state.previewEditableFile === load.file
        && state.pdfEngine === load.engine
        && state.pdfDocument === load.sourceDocument) throw load.controller.signal.reason;
      if (!isCurrentPdfCellGuideLoad(load)) return null;
      throw error;
    } finally {
      if (timeout) clearTimeout(timeout);
      if (guideDocument) {
        try {
          await guideDocument.destroy();
        } catch {
          // A failed/stale guide PDF is discarded without affecting the actual preview.
        }
      }
      if (state.pdfCellGuideLoad === load) state.pdfCellGuideLoad = null;
    }
  })();
  return load.promise;
}

function isCurrentPdfCellGuide(guide) {
  return Boolean(guide) && state.pdfCellGuide === guide
    && state.renderToken === guide.renderToken
    && state.previewEditableFile === guide.file
    && state.pdfEngine === guide.engine
    && state.pdfDocument === guide.sourceDocument
    && state.previewMode === 'pdf';
}

async function buildPdfCellGuidePageMap(guide, pageIndex) {
  if (!isCurrentPdfCellGuide(guide)) return null;
  const pageNumber = pageIndex + 1;
  if (!Number.isInteger(pageIndex) || pageIndex < 0 || pageNumber > guide.document.numPages) {
    throw new RangeError('Страница карты ячеек не существует в PDF.');
  }
  const [guidePage, sourcePage] = await Promise.all([
    guide.document.getPage(pageNumber),
    guide.sourceDocument.getPage(pageNumber),
  ]);
  if (!isCurrentPdfCellGuide(guide)) return null;
  const guideViewport = guidePage.getViewport({ scale: 1 });
  const sourceViewport = sourcePage.getViewport({ scale: 1 });
  if (guidePage.rotate !== sourcePage.rotate
    || Math.abs(guideViewport.width - sourceViewport.width) > 0.25
    || Math.abs(guideViewport.height - sourceViewport.height) > 0.25) {
    throw new Error(`Размер страницы ${pageNumber} в карте ячеек не совпадает с PDF предпросмотра.`);
  }

  const scale = pdfCellGuideRasterScale(guideViewport.width, guideViewport.height);
  const rasterViewport = guidePage.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.ceil(rasterViewport.width));
  canvas.height = Math.max(1, Math.ceil(rasterViewport.height));
  const context = canvas.getContext('2d', { alpha: false, willReadFrequently: true });
  if (!context) throw new Error('Не удалось создать растровую карту ячеек PDF.');
  await guidePage.render({
    canvasContext: context,
    viewport: rasterViewport,
    background: '#ffffff',
  }).promise;
  if (!isCurrentPdfCellGuide(guide)) return null;
  const imageData = context.getImageData(0, 0, canvas.width, canvas.height);
  const rectangles = extractPdfCellGuideRectangles(imageData, guide.manifest.cells, {
    coordinateWidth: rasterViewport.width,
    coordinateHeight: rasterViewport.height,
  });
  const lines = buildPdfCellGuideLines(rectangles, {
    rasterWidth: canvas.width,
    rasterHeight: canvas.height,
    // Snap the two color-fill edges around a thin shared cell border to one guide.
    tolerancePixels: Math.max(1, 2 * scale),
  });
  const pageMap = { pageIndex, rectangles, lines, rasterWidth: canvas.width, rasterHeight: canvas.height };
  guide.pageMaps.set(pageIndex, pageMap);
  return pageMap;
}

async function ensurePdfCellGuidePageMap(pageIndex, guide = state.pdfCellGuide) {
  if (!guide || !isCurrentPdfCellGuide(guide)) return null;
  const cached = guide.pageMaps.get(pageIndex);
  if (cached) return cached;
  const pending = guide.pageMapLoads.get(pageIndex);
  if (pending) return pending;
  const promise = buildPdfCellGuidePageMap(guide, pageIndex);
  guide.pageMapLoads.set(pageIndex, promise);
  try {
    return await promise;
  } finally {
    if (guide.pageMapLoads.get(pageIndex) === promise) guide.pageMapLoads.delete(pageIndex);
  }
}

function renderPdfCellSelectionOverlay() {
  removePdfCellSelectionOverlay();
  const paper = state.pdfPaper;
  const guide = state.pdfCellGuide;
  const pageMap = guide?.pageMaps.get(state.pageIndex);
  const paperWidth = paper?.clientWidth || 0;
  const paperHeight = paper?.clientHeight || 0;
  if (!paper || !paperWidth || !paperHeight || !pageMap?.rectangles.length
    || state.previewMode !== 'pdf' || state.renderedPdfPageIndex !== state.pageIndex
    || !isCurrentPdfCellGuide(guide)) return false;

  const overlay = document.createElement('div');
  overlay.className = 'pdf-cell-selection-overlay';
  overlay.setAttribute('aria-label', `Границы ячеек по PDF ${previewEngineLabel(state.pdfEngine)}`);
  overlay.classList.toggle('cell-anchor-mode', state.cellSelectionMode);
  overlay.classList.toggle('condition-cell-mode', state.conditionCellSelectionMode);
  paper.appendChild(overlay);

  for (const line of pageMap.lines) {
    const guideLine = document.createElement('div');
    guideLine.className = `pdf-cell-guide-line ${line.orientation}`;
    guideLine.style.position = 'absolute';
    if (line.orientation === 'horizontal') {
      guideLine.style.left = `${line.start * 100}%`;
      guideLine.style.top = `${line.coordinate * 100}%`;
      guideLine.style.width = `${(line.end - line.start) * 100}%`;
      guideLine.style.height = '1px';
    } else {
      guideLine.style.left = `${line.coordinate * 100}%`;
      guideLine.style.top = `${line.start * 100}%`;
      guideLine.style.width = '1px';
      guideLine.style.height = `${(line.end - line.start) * 100}%`;
    }
    overlay.appendChild(guideLine);
  }

  for (const rect of pageMap.rectangles) {
    const sourceCell = state.wordAnalysis?.tables?.[rect.tableIndex]?.rows?.[rect.rowIndex]?.cells?.[rect.cellIndex];
    if (!sourceCell) continue;
    const cell = document.createElement('div');
    cell.className = 'cell-anchor-target';
    cell.dataset.cellAnchorKey = `${rect.tableIndex}:${rect.rowIndex}:${rect.cellIndex}`;
    cell.setAttribute('role', 'button');
    cell.tabIndex = state.cellSelectionMode || state.conditionCellSelectionMode ? 0 : -1;
    cell.style.left = `${rect.left * 100}%`;
    cell.style.top = `${rect.top * 100}%`;
    cell.style.width = `${rect.width * 100}%`;
    cell.style.height = `${rect.height * 100}%`;
    const cellText = getTableCellText(sourceCell, state.wordAnalysis.wordNs).replace(/\s+/g, ' ').trim();
    cell.setAttribute('aria-label', `Таблица ${rect.tableIndex + 1}, строка ${rect.rowIndex + 1}, ячейка ${rect.cellIndex + 1}${cellText ? `: ${cellText.slice(0, 120)}` : ''}`);
    cell.style.position = 'absolute';
    cell.addEventListener('click', (event) => {
      if ((!state.cellSelectionMode && !state.conditionCellSelectionMode) || state.processing || state.copyingFailedFiles) return;
      event.preventDefault();
      event.stopPropagation();
      const selection = {
        tableIndex: rect.tableIndex,
        rowIndex: rect.rowIndex,
        cellIndex: rect.cellIndex,
        sourceCell,
      };
      if (state.conditionCellSelectionMode) chooseConditionCell(selection);
      else chooseTableCell(selection, cell, paper);
    });
    cell.addEventListener('keydown', (event) => {
      if (event.key !== 'Enter' && event.key !== ' ') return;
      event.preventDefault();
      cell.click();
    });
    overlay.appendChild(cell);
  }

  if (!overlay.querySelector('.cell-anchor-target')) {
    overlay.remove();
    return false;
  }
  state.pdfCellSelectionOverlay = overlay;
  refreshCellAnchorClasses();
  return true;
}

function refreshPdfCellSelectionOverlay() {
  const hasSelectedCell = Boolean(state.selectedCellAnchor || getSelectedConditionCellAnchor());
  if (state.previewMode !== 'pdf' || state.renderedPdfPageIndex !== state.pageIndex
    || (!state.cellSelectionMode && !state.conditionCellSelectionMode && !hasSelectedCell)) {
    removePdfCellSelectionOverlay();
    return false;
  }
  return renderPdfCellSelectionOverlay();
}

function chooseConditionCell(target) {
  const placement = getSelectedPlacement();
  const anchor = makeConditionCellAnchor(target.tableIndex, target.rowIndex, target.cellIndex, 'explicit');
  if (!isConditionalPlacement(placement) || !anchor) {
    state.conditionCellSelectionMode = false;
    state.reopenPlacementRulesAfterConditionCell = false;
    state.collectPlacementValuesAfterConditionCell = false;
    removePdfCellSelectionOverlay();
    refreshCellAnchorClasses();
    updateTableAnchorControls();
    showToast('Сначала выберите условную позицию, затем ячейку с фамилией.', 'error');
    return;
  }
  placement.conditionCellAnchor = anchor;
  state.conditionCellSelectionMode = false;
  state.cellSelectionMode = false;
  refreshPdfCellSelectionOverlay();
  invalidateResults();
  refreshCellAnchorClasses();
  updateTableAnchorControls();
  showToast(anchor.sampleText
    ? `Для этой позиции выбрана ячейка ФИО: «${anchor.sampleText.slice(0, 70)}».`
    : 'Ячейка ФИО для этой позиции выбрана, но в ней нет текста.');
  if (state.reopenPlacementRulesAfterConditionCell) {
    const shouldCollectValues = state.collectPlacementValuesAfterConditionCell;
    state.reopenPlacementRulesAfterConditionCell = false;
    state.collectPlacementValuesAfterConditionCell = false;
    openPlacementRulesDialog();
    if (shouldCollectValues) void collectUniquePlacementValues();
  }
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
  const fallbackPageSize = analysis.pages[state.pageIndex]?.size || analysis.pages[0]?.size || { width: 11906, height: 16838 };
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
    pageIndex: state.pageIndex,
    samplePageSize: { width: pageSize.width, height: pageSize.height },
    paragraphLeftX: (paragraphRect.left - pageRect.left) / pageRect.width,
    paragraphTopY: (paragraphRect.top - pageRect.top) / pageRect.height,
    defaultX: x,
    defaultY: y,
    cellWidthRatio: cellRect.width / pageRect.width,
  };
  state.cellSelectionMode = false;
  state.conditionCellSelectionMode = false;
  refreshPdfCellSelectionOverlay();
  state.selectedPlacementId = null;
  invalidateResults();
  refreshCellAnchorClasses();
  renderPlacementOverlays();
  updatePlacementTools();
  showToast('Ячейка выбрана. Теперь нажмите «Вставить в ячейку».');
}

function clearTableAnchor() {
  state.cellSelectionMode = false;
  state.conditionCellSelectionMode = false;
  state.selectedCellAnchor = null;
  refreshPdfCellSelectionOverlay();
  refreshCellAnchorClasses();
  updatePlacementTools();
}

function clearConditionCellAnchor() {
  const placement = getSelectedPlacement();
  if (!placement || !isConditionalPlacement(placement)) return;
  state.conditionCellSelectionMode = false;
  state.cellSelectionMode = false;
  placement.conditionCellAnchor = defaultConditionCellAnchorForTarget(placement.cellAnchor);
  refreshPdfCellSelectionOverlay();
  invalidateResults();
  refreshCellAnchorClasses();
  updateTableAnchorControls();
  updateProcessButton();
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
  elements.placementPreviewControl.hidden = !onCurrentPage;
  elements.placeImageButtonText.textContent = state.selectedCellAnchor ? 'Вставить в ячейку' : 'Вставить на страницу';
  if (onCurrentPage) {
    const conditional = isConditionalPlacement(placement);
    const previewOptions = conditional ? getConditionalPreviewAssetOptions(placement) : new Map();
    let previewAssetId = conditional ? getPlacementPreviewAssetId(placement) : placement.assetId;
    if (conditional && !previewOptions.has(previewAssetId)) {
      previewAssetId = placement.assetId;
      state.previewAssetByPlacement.set(placement.id, previewAssetId);
    }
    if (conditional && !state.previewAssetByPlacement.has(placement.id)) {
      state.previewAssetByPlacement.set(placement.id, previewAssetId);
    }
    const geometry = getPlacementGeometryForAsset(placement, previewAssetId);
    const percent = Math.round((geometry?.width ?? placement.width) * 100);
    elements.placementWidth.value = String(percent);
    elements.placementWidthLabel.textContent = `${percent}%`;
    elements.placementPreviewControl.hidden = !conditional;
    if (conditional) {
      elements.placementPreviewAsset.replaceChildren(...Array.from(previewOptions, ([assetId, label]) => {
        const option = document.createElement('option');
        option.value = assetId;
        option.textContent = label;
        return option;
      }));
      elements.placementPreviewAsset.value = previewAssetId;
      elements.placementPreviewAsset.disabled = state.processing || state.copyingFailedFiles || previewOptions.size < 2;
    }
    elements.placementSelect.replaceChildren(...state.placements.map((item, index) => {
      const option = document.createElement('option');
      const asset = getAsset(item.assetId);
      option.value = item.id;
      option.textContent = `${index + 1}. ${asset?.name || 'Изображение'} · стр. ${item.pageIndex + 1}`;
      return option;
    }));
    elements.placementSelect.value = placement.id;
    elements.placementModeSelect.value = isConditionalPlacement(placement) ? 'condition' : 'always';
    elements.placementConditionSettingsButton.hidden = !isConditionalPlacement(placement);
    elements.placementSelect.disabled = state.processing || state.copyingFailedFiles;
    elements.placementModeSelect.disabled = state.processing || state.copyingFailedFiles;
    elements.placementConditionSettingsButton.disabled = state.processing || state.copyingFailedFiles;
    const asset = getAsset(previewAssetId);
    elements.guidanceText.textContent = !asset
      ? 'Выберите изображение и перетащите его на лист.'
      : conditional
        ? 'Выберите файл для проверки; размер и положение сохраняются отдельно для него. Можно перемещать и менять размер прямо на странице.'
        : 'Перетаскивайте изображение за центр; размер меняется за нижний правый угол.';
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
  updatePlaceImageButton();
  refreshSelectionClasses();
  updateTableAnchorControls();
  updateProcessButton();
}

function ensurePlacementCondition(placement) {
  if (!placement.condition || typeof placement.condition !== 'object') placement.condition = { rules: [] };
  if (!Array.isArray(placement.condition.rules)) placement.condition.rules = [];
  return placement.condition;
}

function appendAssetOptions(select, selectedAssetId) {
  select.replaceChildren();
  if (!state.assets.length) {
    const empty = document.createElement('option');
    empty.value = '';
    empty.textContent = 'Нет загруженных файлов';
    select.appendChild(empty);
    return;
  }
  const placeholder = document.createElement('option');
  placeholder.value = '';
  placeholder.textContent = 'Выберите файл…';
  select.appendChild(placeholder);
  for (const asset of state.assets) {
    const option = document.createElement('option');
    option.value = asset.id;
    option.textContent = asset.name;
    select.appendChild(option);
  }
  select.value = state.assets.some((asset) => asset.id === selectedAssetId)
    ? selectedAssetId
    : '';
}

function renderPlacementRulesDialog() {
  const placement = getSelectedPlacement();
  if (!placement || !isConditionalPlacement(placement)) return;
  const condition = ensurePlacementCondition(placement);
  const busy = state.processing || state.copyingFailedFiles || state.conditionValuesScanRunning;
  const activeTableMappingError = state.previewMode === 'pdf' ? null : state.tableTargetMappingError;
  const previewReadyForCellSelection = isCurrentPreviewPageReady()
    && Boolean(state.wordAnalysis?.tables?.length) && !activeTableMappingError;
  appendAssetOptions(elements.placementFallbackAsset, placement.assetId);
  elements.placementFallbackAsset.disabled = busy || state.assets.length === 0;
  elements.choosePlacementValuesCellButton.disabled = busy || !previewReadyForCellSelection;
  elements.choosePlacementValuesCellButton.textContent = placement.conditionCellAnchor
    ? 'Выбрать другую ячейку ФИО'
    : 'Выбрать ячейку ФИО';
  elements.placementValuesCellHint.textContent = placement.conditionCellAnchor
    ? `Источник выбран: таблица ${placement.conditionCellAnchor.tableIndex + 1}, строка ${placement.conditionCellAnchor.rowIndex + 1}, ячейка ${placement.conditionCellAnchor.cellIndex + 1}${placement.conditionCellAnchor.sampleText ? ` — «${placement.conditionCellAnchor.sampleText.slice(0, 80)}»` : ''}.`
    : activeTableMappingError
      ? activeTableMappingError
      : previewReadyForCellSelection
        ? `Выберите ячейку с фамилией на странице ${previewEngineLabel(state.pdfEngine)}.`
        : 'Для выбора источника дождитесь готовности предпросмотра таблицы.';
  elements.collectPlacementValuesButton.disabled = busy || !state.wordFiles.length || !state.assets.length;
  elements.collectPlacementValuesButton.title = placement.conditionCellAnchor
    ? 'Сканировать выбранную ячейку во всех Word-документах.'
    : 'Сначала выберите ячейку ФИО; если нажать эту кнопку, сбор начнётся сразу после выбора.';
  elements.collectPlacementValuesButton.textContent = state.conditionValuesScanRunning
    ? 'Сканируем документы…'
    : placement.conditionCellAnchor
      ? 'Собрать уникальные значения из ячейки'
      : 'Выбрать ячейку и собрать значения';
  elements.placementValuesScanHint.textContent = !state.wordFiles.length
    ? 'Сначала выберите папку с документами DOC/DOCX/ODT.'
    : !state.assets.length
      ? 'Добавьте изображение, которому будут назначены найденные значения.'
      : placement.conditionCellAnchor
        ? 'Сканирует выбранную ячейку во всех DOC/DOCX/ODT, добавляет непустые значения и предупреждает о числе пустых ячеек.'
        : 'При нажатии сначала откроется выбор ячейки ФИО; после выбора сканирование запустится автоматически.';
  elements.placementValuesScanStatus.hidden = !state.conditionValuesScanStatus;
  elements.placementValuesScanStatus.textContent = state.conditionValuesScanStatus;
  elements.placementValuesScanStatus.dataset.error = String(state.conditionValuesScanError);
  elements.placementValuesScanStatus.dataset.warning = String(state.conditionValuesScanWarning);
  elements.closePlacementRulesDialog.disabled = state.conditionValuesScanRunning;
  elements.donePlacementRulesButton.disabled = state.conditionValuesScanRunning;
  elements.placementRuleList.replaceChildren();
  if (condition.rules.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'placement-rule-empty';
    empty.textContent = 'Соберите значения из ячейки или добавьте фамилию вручную.';
    elements.placementRuleList.appendChild(empty);
  }

  condition.rules.forEach((rule, index) => {
    const row = document.createElement('div');
    row.className = 'placement-rule-row';
    row.setAttribute('role', 'listitem');

    const surnameLabel = document.createElement('label');
    surnameLabel.textContent = `${rule.exactMatch ? 'Значение' : 'Фамилия'} ${index + 1}`;
    const surnameInput = document.createElement('input');
    surnameInput.type = 'text';
    surnameInput.autocomplete = 'off';
    surnameInput.placeholder = rule.exactMatch ? 'Значение из ячейки' : 'Например, Иванов';
    if (rule.exactMatch) surnameInput.title = 'Собранное значение сопоставляется целиком; регистр, порядок слов и знаки препинания не учитываются.';
    surnameInput.value = rule.matchText || '';
    surnameInput.disabled = busy;
    surnameInput.addEventListener('input', () => {
      rule.matchText = surnameInput.value;
      invalidateResults();
      updatePlacementTools();
    });
    surnameLabel.appendChild(surnameInput);

    const assetLabel = document.createElement('label');
    assetLabel.textContent = rule.exactMatch ? 'Изображение для значения' : 'Файл для этой фамилии';
    const assetSelect = document.createElement('select');
    appendAssetOptions(assetSelect, rule.assetId);
    assetSelect.disabled = busy || state.assets.length === 0;
    assetSelect.addEventListener('change', () => {
      rule.assetId = assetSelect.value;
      invalidateResults();
      updatePlacementTools();
    });
    assetLabel.appendChild(assetSelect);

    const removeButton = document.createElement('button');
    removeButton.className = 'placement-rule-remove';
    removeButton.type = 'button';
    removeButton.textContent = '×';
    removeButton.setAttribute('aria-label', `Удалить правило «${rule.matchText || `${rule.exactMatch ? 'Значение' : 'Фамилия'} ${index + 1}`}»`);
    removeButton.disabled = busy;
    removeButton.addEventListener('click', () => {
      condition.rules.splice(index, 1);
      invalidateResults();
      renderPlacementRulesDialog();
    });

    row.append(surnameLabel, assetLabel, removeButton);
    elements.placementRuleList.appendChild(row);
  });

  const count = condition.rules.length;
  elements.placementRuleCount.textContent = `${count} ${count === 1 ? 'правило' : count > 1 && count < 5 ? 'правила' : 'правил'}`;
  elements.addPlacementRuleButton.disabled = busy || state.assets.length === 0;
}

function openPlacementRulesDialog() {
  const placement = getSelectedPlacement();
  if (!placement || !isConditionalPlacement(placement)) return;
  if (!elements.placementRulesDialog.open && !state.conditionValuesScanRunning) setPlacementValuesScanStatus('');
  renderPlacementRulesDialog();
  if (!elements.placementRulesDialog.open) elements.placementRulesDialog.showModal();
}

async function choosePlacementValuesCellFromDialog(collectAfterSelection = false) {
  const placement = getSelectedPlacement();
  if (!placement || !isConditionalPlacement(placement)) return;
  const activeTableMappingError = state.previewMode === 'pdf' ? null : state.tableTargetMappingError;
  const canSelectConditionCell = isCurrentPreviewPageReady()
    && Boolean(state.wordAnalysis?.tables?.length) && !activeTableMappingError;
  if (!canSelectConditionCell) {
    setPlacementValuesScanStatus(activeTableMappingError || 'Подготовьте предпросмотр и перейдите на страницу с таблицей, затем повторите выбор.', true);
    return;
  }

  state.reopenPlacementRulesAfterConditionCell = true;
  state.collectPlacementValuesAfterConditionCell = collectAfterSelection;
  elements.placementRulesDialog.close();
  if (!state.conditionCellSelectionMode) {
    const activated = await activateTableCellSelectionMode('condition');
    if (!activated) {
      state.reopenPlacementRulesAfterConditionCell = false;
      state.collectPlacementValuesAfterConditionCell = false;
      openPlacementRulesDialog();
      setPlacementValuesScanStatus('Не удалось показать ячейки на этой странице. Перейдите на страницу с таблицей и повторите выбор.', true);
    }
  }
}

function addPlacementRule() {
  const placement = getSelectedPlacement();
  if (!placement || !isConditionalPlacement(placement)) return;
  const condition = ensurePlacementCondition(placement);
  const defaultAsset = state.assets.find((asset) => asset.id !== placement.assetId) || state.assets[0];
  condition.rules.push({ matchText: '', assetId: defaultAsset?.id || '' });
  invalidateResults();
  renderPlacementRulesDialog();
  elements.placementRuleList.querySelector('.placement-rule-row:last-child input')?.focus();
}

function setPlacementValuesScanStatus(text, error = false, title = '', warning = false) {
  state.conditionValuesScanStatus = text;
  state.conditionValuesScanError = error;
  state.conditionValuesScanWarning = warning;
  elements.placementValuesScanStatus.hidden = !text;
  elements.placementValuesScanStatus.textContent = text;
  elements.placementValuesScanStatus.dataset.error = String(error);
  elements.placementValuesScanStatus.dataset.warning = String(warning);
  elements.placementValuesScanStatus.title = title;
}

async function collectUniquePlacementValues() {
  if (state.conditionValuesScanRunning) return;
  const placement = getSelectedPlacement();
  if (!placement || !isConditionalPlacement(placement)) return;
  if (!placement.conditionCellAnchor) {
    await choosePlacementValuesCellFromDialog(true);
    return;
  }
  if (!state.wordFiles.length) {
    setPlacementValuesScanStatus('В выбранной папке нет Word-документов для сканирования.', true);
    return;
  }
  if (!state.assets.length) {
    setPlacementValuesScanStatus('Сначала добавьте изображения, которым будут назначены значения.', true);
    return;
  }

  const condition = ensurePlacementCondition(placement);
  const previousRules = condition.rules.slice();
  const files = [...state.wordFiles];
  const values = new Map();
  const errors = [];
  let emptyCellCount = 0;
  let readCount = 0;
  state.conditionValuesScanRunning = true;
  setPlacementValuesScanStatus(`Сканирование выбранной ячейки: 0 из ${files.length} документов…`);
  syncBusyControls();
  renderPlacementRulesDialog();

  try {
    for (let index = 0; index < files.length; index += 1) {
      const file = files[index];
      try {
        const editableFile = await getEditableWordFile(file);
        const value = await getTableCellTextFromDocx(await editableFile.arrayBuffer(), placement.conditionCellAnchor);
        const key = getFioValueKey(value);
        if (!key) {
          emptyCellCount += 1;
        } else if (!values.has(key)) {
          values.set(key, value);
        }
        readCount += 1;
      } catch (error) {
        errors.push({ path: relativePath(file), message: error.message || 'ошибка чтения ячейки' });
      }
      if ((index + 1) % 10 === 0 || index + 1 === files.length) {
        setPlacementValuesScanStatus(
          `Сканирование: ${index + 1} из ${files.length}; уникальных значений — ${values.size}; пропущено — ${errors.length}.`,
          false,
        );
        await new Promise((resolve) => setTimeout(resolve, 0));
      }
    }

    if (!values.size) {
      const emptyNote = emptyCellCount ? ` Пустых ячеек: ${emptyCellCount}.` : '';
      const message = errors.length
        ? `Не найдено значений. Прочитано: ${readCount}; пропущено с ошибкой: ${errors.length}.${emptyNote}`
        : `В выбранной ячейке нет непустых значений (${readCount} документов проверено; пустых ячеек: ${emptyCellCount}).`;
      setPlacementValuesScanStatus(
        message,
        errors.length > 0,
        errors.slice(0, 3).map((item) => `${item.path}: ${item.message}`).join('\n'),
        emptyCellCount > 0,
      );
      if (emptyCellCount > 0) {
        showToast(`Внимание: в ${emptyCellCount} документах выбранная ячейка пуста — значения для них не собраны.`, 'warning');
      }
      return;
    }

    const oldExactRules = new Map();
    for (const rule of previousRules) {
      if (!rule.exactMatch) continue;
      const key = getFioValueKey(rule.matchText);
      if (key && !oldExactRules.has(key)) oldExactRules.set(key, rule);
    }
    const collectedKeys = new Set(values.keys());
    const collectedRules = [...values.entries()].map(([key, matchText]) => {
      const oldRule = oldExactRules.get(key);
      return {
        matchText,
        assetId: oldRule && state.assets.some((asset) => asset.id === oldRule.assetId) ? oldRule.assetId : '',
        exactMatch: true,
      };
    });
    const preservedRules = previousRules.filter((rule) => {
      if (!isConditionTextUsable(rule.matchText)) return false;
      if (!rule.exactMatch) return true;
      return !collectedKeys.has(getFioValueKey(rule.matchText));
    });
    condition.rules = [...collectedRules, ...preservedRules];
    invalidateResults();
    renderPlacementRulesDialog();
    updateProcessButton();

    const skippedNote = errors.length ? `; с ошибкой пропущено ${errors.length}` : '';
    const emptyNote = emptyCellCount ? `; пустых ячеек ${emptyCellCount} — значения для них не собраны` : '';
    const status = `Добавлено уникальных значений: ${values.size}. Прочитано ${readCount} из ${files.length}${emptyNote}${skippedNote}. Назначьте изображение для каждой новой строки.`;
    setPlacementValuesScanStatus(
      status,
      errors.length > 0,
      errors.slice(0, 3).map((item) => `${item.path}: ${item.message}`).join('\n'),
      emptyCellCount > 0,
    );
    if (emptyCellCount > 0) {
      showToast(`Внимание: в ${emptyCellCount} документах выбранная ячейка пуста — значения для них не собраны.`, 'warning');
    }
  } catch (error) {
    setPlacementValuesScanStatus(`Не удалось собрать значения: ${error.message || 'ошибка чтения документов.'}`, true);
  } finally {
    state.conditionValuesScanRunning = false;
    renderPlacementRulesDialog();
    syncBusyControls();
  }
}

function updatePlacementElement(element, geometry, pageRect, asset) {
  const bounded = { ...geometry };
  clampPlacement(bounded, asset, pageRect);
  element.style.left = `${bounded.x * 100}%`;
  element.style.top = `${bounded.y * 100}%`;
  element.style.width = `${bounded.width * 100}%`;
  return bounded;
}

function getConditionalPreviewAssetOptions(placement) {
  const options = new Map();
  const fallback = getAsset(placement.assetId);
  if (fallback) options.set(fallback.id, `По умолчанию · ${fallback.name}`);
  for (const rule of placement.condition?.rules || []) {
    const asset = getAsset(rule.assetId);
    if (!asset) continue;
    const text = String(rule.matchText || '').trim() || 'условие';
    const current = options.get(asset.id);
    if (current) {
      options.set(asset.id, `${current} · ${text}`);
    } else {
      options.set(asset.id, `Для «${text}» · ${asset.name}`);
    }
  }
  return options;
}

function getPlacementPreviewAssetId(placement) {
  if (!isConditionalPlacement(placement)) return placement.assetId;
  const options = getConditionalPreviewAssetOptions(placement);
  const selected = state.previewAssetByPlacement.get(placement.id);
  return options.has(selected) ? selected : placement.assetId;
}

function getCurrentPreviewPageSizeInTwips() {
  if (state.previewMode === 'docx') {
    return state.wordAnalysis?.pages?.[state.pageIndex]?.size || null;
  }
  const pageSize = state.pdfPageSize;
  return pageSize?.width && pageSize?.height
    ? { width: pageSize.width * 20, height: pageSize.height * 20 }
    : null;
}

function applyPreviewPositionToSourceGeometry(placement, geometry, previewGeometry, boundedGeometry) {
  if (previewGeometry.mapped && placement.cellAnchor) {
    const sampleSize = placement.cellAnchor.samplePageSize;
    const currentSize = getCurrentPreviewPageSizeInTwips();
    if (sampleSize?.width && sampleSize?.height && currentSize?.width && currentSize?.height) {
      geometry.x += (boundedGeometry.x - previewGeometry.geometry.x) * currentSize.width / sampleSize.width;
      geometry.y += (boundedGeometry.y - previewGeometry.geometry.y) * currentSize.height / sampleSize.height;
    }
    return;
  }
  geometry.x = boundedGeometry.x;
  geometry.y = boundedGeometry.y;
}

function getPlacementPreviewGeometry(placement, geometry) {
  const sourceFile = state.placementSourceFiles.get(placement.id);
  const differentSample = Boolean(sourceFile && state.sampleFile && sourceFile !== state.sampleFile);
  const needsMapping = Boolean(differentSample && placement.cellAnchor);
  const fallback = {
    geometry: needsMapping ? null : { ...geometry },
    mapped: false,
    differentSample,
    mappingUnavailable: needsMapping,
    missingCell: false,
  };
  if (!placement.cellAnchor) return fallback;
  if (placement.pageIndex !== state.pageIndex) return fallback;

  const targetKey = `[data-cell-anchor-key="${CSS.escape(cellAnchorKey(placement.cellAnchor))}"]`;
  if (state.previewMode === 'docx' && needsMapping) {
    const page = state.docxPages[state.pageIndex];
    const cell = page?.querySelector(targetKey);
    if (!page || !cell) return { ...fallback, mappingUnavailable: false, missingCell: true };
    const pageSize = state.wordAnalysis?.pages?.[state.pageIndex]?.size;
    const sampleSize = placement.cellAnchor.samplePageSize;
    const paragraphLeftX = Number(placement.cellAnchor.paragraphLeftX);
    const paragraphTopY = Number(placement.cellAnchor.paragraphTopY);
    const paragraph = Array.from(cell.querySelectorAll('p'))
      .find((candidate) => candidate.closest('td, th') === cell);
    const paragraphBounds = getTextRangeBounds(paragraph || cell);
    const pageRect = page.getBoundingClientRect();
    if (!paragraphBounds || !pageRect.width || !pageRect.height
      || !pageSize?.width || !pageSize?.height || !sampleSize?.width || !sampleSize?.height
      || !Number.isFinite(paragraphLeftX) || !Number.isFinite(paragraphTopY)) {
      return { ...fallback, mappingUnavailable: true };
    }
    const paragraphX = (paragraphBounds.left - pageRect.left) / pageRect.width;
    const paragraphY = (paragraphBounds.top - pageRect.top) / pageRect.height;
    return {
      geometry: {
        ...geometry,
        x: paragraphX + (geometry.x - paragraphLeftX) * sampleSize.width / pageSize.width,
        y: paragraphY + (geometry.y - paragraphTopY) * sampleSize.height / pageSize.height,
      },
      mapped: true,
      differentSample,
    };
  }

  const pageSize = state.pdfPageSize;
  if (state.previewMode !== 'pdf' || state.renderedPdfPageIndex !== state.pageIndex
    || !state.pdfCellSelectionOverlay || !state.pdfPaper || !pageSize) return fallback;

  const cell = state.pdfCellSelectionOverlay.querySelector(targetKey);
  if (!cell) return { ...fallback, mappingUnavailable: false, missingCell: differentSample };
  const sampleSize = placement.cellAnchor.samplePageSize;
  const paragraphLeftX = Number(placement.cellAnchor.paragraphLeftX);
  const paragraphTopY = Number(placement.cellAnchor.paragraphTopY);
  const paragraph = Array.from(cell.querySelectorAll('p'))
    .find((candidate) => candidate.closest('td, th') === cell);
  const paragraphBounds = getTextRangeBounds(paragraph || cell);
  const overlayRect = state.pdfCellSelectionOverlay.getBoundingClientRect();
  const displayScaleX = state.pdfPaper.clientWidth / pageSize.width;
  const displayScaleY = state.pdfPaper.clientHeight / pageSize.height;
  if (!paragraphBounds || !sampleSize?.width || !sampleSize?.height
    || !Number.isFinite(paragraphLeftX) || !Number.isFinite(paragraphTopY)
    || !Number.isFinite(displayScaleX) || displayScaleX <= 0
    || !Number.isFinite(displayScaleY) || displayScaleY <= 0) {
    return { ...fallback, mappingUnavailable: needsMapping };
  }

  const paragraphX = (paragraphBounds.left - overlayRect.left) / displayScaleX;
  const paragraphY = (paragraphBounds.top - overlayRect.top) / displayScaleY;
  const offsetXPoints = (geometry.x - paragraphLeftX) * sampleSize.width / 20;
  const offsetYPoints = (geometry.y - paragraphTopY) * sampleSize.height / 20;
  return {
    geometry: {
      ...geometry,
      x: (paragraphX + offsetXPoints) / pageSize.width,
      y: (paragraphY + offsetYPoints) / pageSize.height,
    },
    mapped: true,
    differentSample,
  };
}

function removePlacement(placementId) {
  state.placements = state.placements.filter((placement) => placement.id !== placementId);
  state.placementSourceFiles.delete(placementId);
  state.previewAssetByPlacement.delete(placementId);
  if (state.selectedPlacementId === placementId) {
    state.selectedPlacementId = null;
    state.reopenPlacementRulesAfterConditionCell = false;
    state.collectPlacementValuesAfterConditionCell = false;
    state.conditionCellSelectionMode = false;
  }
  invalidateResults();
  renderPlacementOverlays();
  updatePlacementTools();
}

function attachPlacementInteractions(element, placement, pageElement, assetId) {
  element.addEventListener('pointerdown', (event) => {
    if (event.target.closest('.placement-remove')) return;
    event.preventDefault();
    event.stopPropagation();
    const resize = Boolean(event.target.closest('.resize-handle'));
    state.selectedPlacementId = placement.id;
    const geometry = getPlacementGeometryForAsset(placement, assetId, {
      create: isConditionalPlacement(placement) && assetId !== placement.assetId,
    });
    refreshSelectionClasses();
    updatePlacementTools();
    const rect = pageElement.getBoundingClientRect();
    const asset = getAsset(assetId);
    const startX = event.clientX;
    const startY = event.clientY;
    const startXValue = geometry.x;
    const startYValue = geometry.y;
    const startWidth = geometry.width;
    const followsCellPreview = getPlacementPreviewGeometry(placement, geometry).mapped;
    const mode = resize ? 'resize' : 'move';
    let invalidated = false;
    element.setPointerCapture?.(event.pointerId);

    const onMove = (moveEvent) => {
      if (!invalidated) {
        invalidateResults();
        invalidated = true;
      }
      if (mode === 'move') {
        const deltaX = (moveEvent.clientX - startX) / rect.width;
        const deltaY = (moveEvent.clientY - startY) / rect.height;
        if (followsCellPreview) {
          const sampleSize = placement.cellAnchor.samplePageSize;
          const currentSize = getCurrentPreviewPageSizeInTwips();
          if (sampleSize?.width && sampleSize?.height && currentSize?.width && currentSize?.height) {
            geometry.x = startXValue + deltaX * currentSize.width / sampleSize.width;
            geometry.y = startYValue + deltaY * currentSize.height / sampleSize.height;
          } else {
            geometry.x = startXValue + deltaX;
            geometry.y = startYValue + deltaY;
          }
        } else {
          geometry.x = startXValue + deltaX;
          geometry.y = startYValue + deltaY;
        }
      } else {
        geometry.width = startWidth + (moveEvent.clientX - startX) / rect.width;
      }
      const preview = getPlacementPreviewGeometry(placement, geometry);
      if (preview.geometry) {
        const bounded = updatePlacementElement(element, preview.geometry, rect, asset);
        geometry.width = bounded.width;
        applyPreviewPositionToSourceGeometry(placement, geometry, preview, bounded);
      }
      const percent = Math.round(geometry.width * 100);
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

function renderPlacementOverlays(pageElementOverride = null) {
  const pageElement = pageElementOverride || pageElementForCurrentPage();
  if (!pageElement || elements.previewHost.hidden) return;
  pageElement.querySelector('.signature-layer')?.remove();
  const pageRect = getPageDimensions(pageElement);
  const layer = document.createElement('div');
  layer.className = 'signature-layer';
  layer.setAttribute('aria-label', 'Слой размещённых изображений');
  const current = state.placements.filter((placement) => placement.pageIndex === state.pageIndex);
  let selectedCellPreviewStatus = '';

  for (const placement of current) {
    const assetId = getPlacementPreviewAssetId(placement);
    const asset = getAsset(assetId);
    if (!asset) continue;
    const geometry = getPlacementGeometryForAsset(placement, assetId, {
      create: isConditionalPlacement(placement) && assetId !== placement.assetId,
    });
    const preview = getPlacementPreviewGeometry(placement, geometry);
    if (!preview.geometry) {
      if (placement.id === state.selectedPlacementId && placement.cellAnchor) {
        const label = `Ячейка Т${placement.cellAnchor.tableIndex + 1} · строка ${placement.cellAnchor.rowIndex + 1} · ячейка ${placement.cellAnchor.cellIndex + 1}`;
        selectedCellPreviewStatus = preview.missingCell
          ? `${label} не найдена на этой странице образца.`
          : `${label} не удалось сопоставить с текущим предпросмотром.`;
      }
      continue;
    }
    if (placement.id === state.selectedPlacementId && preview.mapped && preview.differentSample) {
      selectedCellPreviewStatus = `Ячейка Т${placement.cellAnchor.tableIndex + 1} · строка ${placement.cellAnchor.rowIndex + 1} · ячейка ${placement.cellAnchor.cellIndex + 1} найдена; предпросмотр пересчитан для этого образца.`;
    }
    if (!preview.mapped) clampPlacement(geometry, asset, pageRect);
    const item = document.createElement('div');
    item.className = `signature-placement${placement.id === state.selectedPlacementId ? ' is-selected' : ''}`;
    item.dataset.placementId = placement.id;
    item.dataset.previewAssetId = assetId;
    item.tabIndex = 0;
    item.setAttribute('role', 'button');
    item.setAttribute('aria-label', `${asset.name}, размещение ${Math.round(preview.geometry.x * 100)} процентов слева и ${Math.round(preview.geometry.y * 100)} процентов сверху`);
    updatePlacementElement(item, preview.geometry, pageRect, asset);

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
    attachPlacementInteractions(item, placement, pageElement, assetId);
    layer.appendChild(item);
  }

  elements.placementPreviewStatus.hidden = !selectedCellPreviewStatus;
  elements.placementPreviewStatus.textContent = selectedCellPreviewStatus;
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
  if (state.cellSelectionMode || state.conditionCellSelectionMode) return;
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
  const defaultFioCellAnchor = defaultConditionCellAnchorForTarget(cellAnchor);
  const placement = {
    id: crypto.randomUUID(),
    assetId,
    mode: 'always',
    pageIndex: targetPageIndex,
    x: cellAnchor
      ? cellAnchor.defaultX - width / 2
      : coordinates?.center ? coordinates.x - width / 2 : coordinates?.x ?? 0.68,
    y: cellAnchor
      ? cellAnchor.defaultY - imageHeight / 2
      : coordinates?.center ? coordinates.y - imageHeight / 2 : coordinates?.y ?? 0.74,
    width,
    ...(cellAnchor ? { cellAnchor } : {}),
    ...(defaultFioCellAnchor ? { conditionCellAnchor: defaultFioCellAnchor } : {}),
  };
  clampPlacement(placement, asset, pageDimensions);
  invalidateResults();
  state.placements.push(placement);
  state.placementSourceFiles.set(placement.id, state.sampleFile);
  state.selectedPlacementId = placement.id;
  renderPlacementOverlays();
  updatePlacementTools();
}

function handleDrop(pageElement, event, pageIndex) {
  event.preventDefault();
  pageElement.classList.remove('page-drop-active');
  if (state.processing || state.cellSelectionMode || state.conditionCellSelectionMode) return;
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
    if (state.cellSelectionMode || state.conditionCellSelectionMode || (state.selectedCellAnchor?.pageIndex === pageIndex && event.target.closest('.cell-anchor-target'))) return;
    const rect = pageElement.getBoundingClientRect();
    const x = (event.clientX - rect.left) / rect.width;
    const y = (event.clientY - rect.top) / rect.height;
    addPlacement(state.activeAssetId, { x, y, center: true });
  });
}

function updatePreviewControls() {
  const count = Math.max(1, state.previewPageCount || 1);
  const page = Math.min(state.pageIndex + 1, count);
  const previewReady = isCurrentPreviewPageReady();
  const controlsBusy = state.processing || state.copyingFailedFiles || state.previewLoading
    || state.pdfPreviewLoading || state.pdfPageRendering || state.cellSelectionPreparing;
  const wordPreviewReady = Boolean(state.sampleFile && isCurrentPreviewPageReady());
  elements.pageControl.hidden = !wordPreviewReady || count <= 1;
  elements.currentPageNumber.textContent = String(page);
  elements.totalPageNumber.textContent = String(count);
  elements.previousPageButton.disabled = controlsBusy || !previewReady || state.pageIndex <= 0;
  elements.nextPageButton.disabled = controlsBusy || !previewReady || state.pageIndex >= count - 1;
  elements.zoomOutButton.disabled = controlsBusy || !previewReady || state.zoom <= 0.55;
  elements.zoomInButton.disabled = controlsBusy || !previewReady || state.zoom >= 1.3;
  elements.zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;
  updatePlaceImageButton();
}

function setPreviewStatus(text, detail = '') {
  elements.previewStatus.hidden = !text;
  elements.previewStatusText.textContent = text || '';
  elements.previewStatus.title = detail || '';
}

function activateDocxPreview() {
  if (!state.docxPages.length) return false;
  state.previewMode = 'docx';
  state.previewPageCount = state.docxPages.length;
  state.pageIndex = Math.max(0, Math.min(state.pageIndex, state.previewPageCount - 1));
  state.docxPages.forEach((page, index) => { page.hidden = index !== state.pageIndex; });
  elements.previewHost.hidden = false;
  elements.previewError.hidden = true;
  elements.docxPreviewMount.hidden = false;
  elements.docxPreviewMount.removeAttribute('aria-hidden');
  elements.docxPreviewMount.inert = false;
  elements.pdfPreviewMount.hidden = true;
  removePdfCellSelectionOverlay();
  refreshCellAnchorClasses();
  const previewIsLocal = isLocalAppOrigin();
  const structuralStatus = previewIsLocal && !state.pdfEngine
    ? 'Не PDF · движок не выбран'
    : 'DOCX-резерв';
  const structuralDetails = !previewIsLocal
    ? 'Сейчас показан приблизительный браузерный docx-preview, не Word и не PDF. В удалённом браузере локальный движок недоступен.'
    : !state.pdfEngine
      ? 'Сейчас показан браузерный docx-preview; он может добавлять табуляции и отличаться от Word. Чтобы увидеть точную страницу, выберите Microsoft Office (Word) или LibreOffice в разделе «Результат». В этом режиме не отображается PDF.'
      : 'Сейчас показан браузерный docx-preview, не Word и не PDF. При локальном запуске приложение переключит страницу на PDF выбранного движка; структура DOCX останется слоем выбора ячеек.';
  setPreviewStatus(structuralStatus, structuralDetails);
  updatePreviewControls();
  updateTableAnchorControls();
  renderPlacementOverlays();
  updatePlacementTools();
  updateProcessButton();
  return true;
}

function getSelectedWordConversionUnavailableReason() {
  return getWordConversionUnavailableReason({
    local: isLocalAppOrigin(),
    apiAvailable: state.capabilities.apiAvailable,
    engine: state.pdfEngine,
    engineAvailable: Boolean(state.capabilities.docxEngines?.[state.pdfEngine] ?? isPdfEngineAvailable(state.pdfEngine)),
  });
}

function getSelectedPdfPreviewUnavailableReason() {
  return getPdfPreviewUnavailableReason({
    local: isLocalAppOrigin(),
    apiAvailable: state.capabilities.apiAvailable,
    engine: state.pdfEngine,
    engineAvailable: isPdfEngineAvailable(state.pdfEngine),
  });
}

async function waitForLocalCapabilities(token) {
  if (!state.capabilitiesLoading && !state.capabilities.apiAvailable) {
    await loadCapabilities({ refresh: true });
  }
  while (state.capabilitiesLoading) {
    await new Promise((resolve) => setTimeout(resolve, 25));
    if (token !== state.renderToken) return false;
  }
  return token === state.renderToken;
}

async function ensureSelectedWordConversionAvailable(token) {
  if (!isLocalAppOrigin()) throw new Error(getSelectedWordConversionUnavailableReason());
  if (!await waitForLocalCapabilities(token)) return false;
  const unavailableReason = getSelectedWordConversionUnavailableReason();
  if (unavailableReason) throw new Error(unavailableReason);
  return true;
}

async function ensureSelectedPdfPreviewAvailable(token) {
  if (!isLocalAppOrigin()) throw new Error(getSelectedPdfPreviewUnavailableReason());
  if (!await waitForLocalCapabilities(token)) return false;
  const unavailableReason = getSelectedPdfPreviewUnavailableReason();
  if (unavailableReason) throw new Error(unavailableReason);
  return true;
}

async function activatePdfPreview() {
  if (state.processing || state.copyingFailedFiles || state.pdfPreviewLoading) return false;
  const unavailableReason = getSelectedPdfPreviewUnavailableReason();
  if (unavailableReason) throw new Error(unavailableReason);

  if (state.pdfDocument) {
    state.previewMode = 'pdf';
    state.previewPageCount = state.pdfDocument.numPages;
    state.pageIndex = Math.max(0, Math.min(state.pageIndex, state.previewPageCount - 1));
    elements.previewHost.hidden = false;
    elements.docxPreviewMount.hidden = true;
    elements.pdfPreviewMount.hidden = false;
    setPreviewStatus(previewEngineLabel(state.pdfEngine));
    updatePreviewControls();
    updateTableAnchorControls();
    if (state.renderedPdfPageIndex !== state.pageIndex) {
      await renderCurrentPdfPage(state.renderToken, state.pdfPreviewDiagnosticId);
    } else {
      refreshPdfCellSelectionOverlay();
      renderPlacementOverlays();
    }
    setPreviewStatus(previewEngineLabel(state.pdfEngine));
    updatePreviewControls();
    updateTableAnchorControls();
    updatePlacementTools();
    return true;
  }

  const editableFile = state.previewEditableFile;
  if (!editableFile) throw new Error(`Не найден подготовленный DOCX для предпросмотра ${previewEngineLabel(state.pdfEngine)}.`);
  const engine = state.pdfEngine;
  const diagnosticId = state.pdfPreviewDiagnosticId || createOfficeDiagnosticId('preview-pdf');
  const token = state.renderToken;
  const controller = new AbortController();
  state.previewController?.abort();
  state.previewController = controller;
  state.pdfPreviewLoading = true;
  setPreviewStatus(`Готовим предпросмотр ${previewEngineLabel(engine)}…`);
  updatePreviewControls();
  updateTableAnchorControls();
  try {
    const buffer = await editableFile.arrayBuffer();
    if (token !== state.renderToken || controller.signal.aborted) return false;
    const rendered = await upgradePreviewToPdf(
      buffer,
      editableFile.name,
      token,
      controller,
      engine,
      diagnosticId,
    );
    if (!rendered || token !== state.renderToken) return false;
    setPreviewStatus(previewEngineLabel(engine));
    updatePreviewControls();
    updateTableAnchorControls();
    updatePlacementTools();
    return true;
  } catch (error) {
    if (token !== state.renderToken) return false;
    state.pdfPreviewLoading = false;
    setPreviewStatus('');
    throw error;
  } finally {
    if (state.previewController === controller) state.previewController = null;
    if (token === state.renderToken) {
      state.pdfPreviewLoading = false;
      updatePreviewControls();
      updateTableAnchorControls();
    }
  }
}

function setSampleFile(file) {
  if (state.sampleFile && state.sampleFile !== file) convertedWordFilesCache.delete(state.sampleFile);
  state.sampleFile = file;
  state.pageIndex = Math.max(0, state.pageIndex);
  state.cellSelectionRequestId += 1;
  state.cellSelectionPreparing = false;
  resetPdfCellGuide();
  removePdfCellSelectionOverlay();
  state.docxPages = [];
  state.docxPageSizes = [];
  state.previewEditableFile = null;
  state.pdfPreviewLoading = false;
  state.pdfDocument = null;
  state.pdfPageSize = null;
  state.pdfPaper = null;
  state.wordAnalysis = null;
  state.previewMode = null;
  state.previewPageCount = 1;
  state.cellSelectionMode = false;
  state.conditionCellSelectionMode = false;
  state.reopenPlacementRulesAfterConditionCell = false;
  state.collectPlacementValuesAfterConditionCell = false;
  state.selectedCellAnchor = null;
  state.tableTargetMappingError = null;
  elements.placementPreviewStatus.hidden = true;
  elements.placementPreviewStatus.textContent = '';
  elements.docxStyles.replaceChildren();
  elements.docxPreviewMount.replaceChildren();
  elements.pdfPreviewMount.replaceChildren();
  elements.sampleSelect.value = String(state.wordFiles.indexOf(file));
  updatePreviewControls();
  updatePlacementTools();
  updateProcessButton();
  if (file) void loadPreview(file);
}

async function convertWordSourceToDocx(file, diagnosticId, engine = state.pdfEngine) {
  if (!isLocalAppOrigin()) {
    throw new Error('Файлы DOC и ODT можно преобразовать только локально выбранным движком. Запустите приложение через Start.bat.');
  }
  engine = requireSelectedConversionEngine(engine);
  const bodyStartedAt = performance.now();
  const body = await file.arrayBuffer();
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=source-docx-request-ready engine=${engine} input_bytes=${body.byteLength} elapsed_ms=${elapsedOfficeDiagnosticMs(bodyStartedAt)}`);
  const requestStartedAt = performance.now();
  let response;
  try {
    const params = new URLSearchParams({ filename: file.name, engine });
    response = await fetch(`/api/convert-to-docx?${params}`, {
      method: 'POST',
      headers: {
        'content-type': 'application/octet-stream',
        ...(diagnosticId ? { 'x-docx-sign-diagnostic-id': diagnosticId } : {}),
      },
      body,
    });
  } catch (error) {
    if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=source-docx-request-failed elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} error_name=${error.name || 'Error'}`);
    throw error;
  }
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=source-docx-response-headers elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=${response.status} engine=${response.headers.get('x-conversion-engine') || 'unknown'}`);
  if (!response.ok) {
    const payload = await response.json().catch(() => ({}));
    throw new Error(payload.error || `Не удалось преобразовать ${extensionOf(file).toUpperCase()} в DOCX (${response.status}).`);
  }
  const responseBodyStartedAt = performance.now();
  const bytes = await response.arrayBuffer();
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=source-docx-response-body-done elapsed_ms=${elapsedOfficeDiagnosticMs(responseBodyStartedAt)} output_bytes=${bytes.byteLength}`);
  if (bytes.byteLength < 100) throw new Error('Выбранный конвертер вернул пустой или повреждённый DOCX.');
  return new File([bytes], wordDocxOutputPath(file.name), { type: DOCX_MIME_TYPE });
}

async function getEditableWordFile(file, { useCache = file === state.sampleFile, diagnosticId, engine = state.pdfEngine } = {}) {
  const extension = extensionOf(file);
  if (extension === 'docx') return file;
  if (!WORD_DOCX_CONVERSION_EXTENSIONS.includes(extension)) {
    throw new Error('Для обработки Word поддерживаются файлы DOC, DOCX и ODT.');
  }
  if (!useCache) return convertWordSourceToDocx(file, diagnosticId, engine);

  let conversions = convertedWordFilesCache.get(file);
  if (!conversions) {
    conversions = new Map();
    convertedWordFilesCache.set(file, conversions);
  }
  let conversion = conversions.get(engine);
  if (!conversion) {
    conversion = convertWordSourceToDocx(file, diagnosticId, engine);
    conversions.set(engine, conversion);
  }
  try {
    return await conversion;
  } catch (error) {
    conversions.delete(engine);
    if (!conversions.size) convertedWordFilesCache.delete(file);
    throw error;
  }
}

async function getWordAnalysis(file, diagnosticId, engine = state.pdfEngine) {
  const editableStartedAt = performance.now();
  const editableFile = await getEditableWordFile(file, { diagnosticId, engine });
  logOfficeDiagnostic(diagnosticId, `client=preview stage=editable-docx-ready elapsed_ms=${elapsedOfficeDiagnosticMs(editableStartedAt)} format=${extensionOf(editableFile)} bytes=${editableFile.size}`);
  const buffer = await editableFile.arrayBuffer();
  const zipStartedAt = performance.now();
  const zip = await JSZip.loadAsync(buffer);
  logOfficeDiagnostic(diagnosticId, `client=preview stage=docx-zip-load-done elapsed_ms=${elapsedOfficeDiagnosticMs(zipStartedAt)} bytes=${buffer.byteLength}`);
  const entry = zip.file('word/document.xml');
  if (!entry) throw new Error('В архиве не найден документ Word (word/document.xml).');
  const xmlExtractionStartedAt = performance.now();
  const xmlText = await entry.async('string');
  logOfficeDiagnostic(diagnosticId, `client=preview stage=document-xml-extract-done elapsed_ms=${elapsedOfficeDiagnosticMs(xmlExtractionStartedAt)} chars=${xmlText.length}`);
  const xmlAnalysisStartedAt = performance.now();
  const xml = new DOMParser().parseFromString(xmlText, 'application/xml');
  const parseError = xml.getElementsByTagName('parsererror')[0];
  if (parseError) throw new Error('Файл DOCX содержит повреждённый XML.');
  const analysis = analyzeWordXml(xml);
  logOfficeDiagnostic(diagnosticId, `client=preview stage=word-analysis-done elapsed_ms=${elapsedOfficeDiagnosticMs(xmlAnalysisStartedAt)}`);
  return { analysis, buffer, editableFile };
}

async function convertToPdf(blobOrFile, filename, {
  signal,
  engine = state.pdfEngine,
  diagnosticId = createOfficeDiagnosticId('preview-pdf'),
} = {}) {
  engine = requireSelectedConversionEngine(engine);
  const bodyStartedAt = performance.now();
  const body = blobOrFile instanceof ArrayBuffer || blobOrFile instanceof Uint8Array
    ? blobOrFile
    : await blobOrFile.arrayBuffer();
  const inputBytes = body.byteLength;
  logOfficeDiagnostic(diagnosticId, `client=pdf-single stage=request-ready engine=${engine} input_bytes=${inputBytes} body_ms=${elapsedOfficeDiagnosticMs(bodyStartedAt)}`);
  const params = new URLSearchParams({ filename, engine });
  const requestStartedAt = performance.now();
  let response;
  try {
    response = await fetch(`/api/convert-to-pdf?${params}`, {
      method: 'POST',
      headers: {
        'content-type': 'application/octet-stream',
        'x-docx-sign-diagnostic-id': diagnosticId,
      },
      body,
      signal,
    });
  } catch (error) {
    logOfficeDiagnostic(diagnosticId, `client=pdf-single stage=request-failed elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} error_name=${error.name || 'Error'}`);
    throw error;
  }
  logOfficeDiagnostic(diagnosticId, `client=pdf-single stage=response-headers elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=${response.status} engine=${response.headers.get('x-conversion-engine') || 'unknown'} content_length=${response.headers.get('content-length') || 'unknown'}`);
  if (!response.ok) {
    const payload = await response.json().catch(() => ({}));
    logOfficeDiagnostic(diagnosticId, `client=pdf-single stage=request-rejected status=${response.status}`);
    throw new Error(payload.error || `Не удалось создать PDF (${response.status}).`);
  }
  const responseBodyStartedAt = performance.now();
  const pdf = await response.blob();
  logOfficeDiagnostic(diagnosticId, `client=pdf-single stage=response-body-done elapsed_ms=${elapsedOfficeDiagnosticMs(responseBodyStartedAt)} pdf_bytes=${pdf.size}`);
  return pdf;
}

async function renderPdfDocument(pdfBlob, token, engine = state.pdfEngine, diagnosticId) {
  const previewStartedAt = performance.now();
  const bytesStartedAt = performance.now();
  const data = new Uint8Array(await pdfBlob.arrayBuffer());
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-buffer-ready elapsed_ms=${elapsedOfficeDiagnosticMs(bytesStartedAt)} pdf_bytes=${data.byteLength}`);
  const documentLoadStartedAt = performance.now();
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-document-load-done elapsed_ms=${elapsedOfficeDiagnosticMs(documentLoadStartedAt)} page_count=${pdf.numPages}`);
  if (token !== state.renderToken) return false;

  state.pdfDocument = pdf;
  state.pdfPageSize = null;
  state.previewPageCount = pdf.numPages;
  state.pageIndex = Math.min(state.pageIndex, pdf.numPages - 1);
  state.previewMode = 'pdf';
  elements.previewHost.hidden = false;
  elements.previewError.hidden = true;
  elements.docxPreviewMount.hidden = true;
  elements.pdfPreviewMount.hidden = false;

  try {
    const rendered = await renderCurrentPdfPage(token, diagnosticId);
    if (!rendered && token === state.renderToken && !state.pdfPageRendering) {
      throw new Error('Не удалось отрисовать страницу PDF. Повторите предпросмотр.');
    }
  } catch (error) {
    if (token === state.renderToken) {
      state.pdfDocument = null;
          state.pdfPageSize = null;
      state.pdfPaper = null;
      state.renderedPdfPageIndex = -1;
      state.previewMode = null;
      state.previewPageCount = 1;
      elements.pdfPreviewMount.hidden = true;
      elements.pdfPreviewMount.replaceChildren();
    }
    throw error;
  }
  if (token !== state.renderToken) return false;
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-ready elapsed_ms=${elapsedOfficeDiagnosticMs(previewStartedAt)} preview_mode=pdf page_count=${pdf.numPages}`);
  return true;
}

async function renderCurrentPdfPage(expectedToken = state.renderToken, diagnosticId) {
  if (!state.pdfDocument || expectedToken !== state.renderToken) return false;
  const pdfDocument = state.pdfDocument;
  const requestedPageIndex = state.pageIndex;
  const requestId = ++state.pdfPageRenderRequestId;
  const isCurrentRequest = () => requestId === state.pdfPageRenderRequestId
    && expectedToken === state.renderToken
    && requestedPageIndex === state.pageIndex
    && pdfDocument === state.pdfDocument;
  state.pdfPageRendering = true;
  state.renderedPdfPageIndex = -1;
  removePdfCellSelectionOverlay();
  updatePreviewControls();
  updateTableAnchorControls();

  try {
    const pageNumber = Math.min(requestedPageIndex + 1, pdfDocument.numPages);
    const pageLoadStartedAt = performance.now();
    const page = await pdfDocument.getPage(pageNumber);
    if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-page-load-done elapsed_ms=${elapsedOfficeDiagnosticMs(pageLoadStartedAt)} page=${pageNumber}`);
    if (!isCurrentRequest()) return false;
    const pageDiagnosticId = pdfPreviewDiagnosticsEnabled ? (diagnosticId || state.pdfPreviewDiagnosticId) : null;
    if (pageDiagnosticId) {
      try {
        await logPdfImageOperatorSummary(page, pageNumber, pageDiagnosticId);
      } catch (error) {
        logOfficeDiagnostic(pageDiagnosticId, `client=preview stage=pdf-image-operators-failed elapsed_ms=${elapsedOfficeDiagnosticMs(pageLoadStartedAt)} page=${pageNumber} error_name=${error?.name || 'Error'}`);
      }
    }
    if (!isCurrentRequest()) return false;
    const baseViewport = page.getViewport({ scale: 1 });
    state.pdfPageSize = { width: baseViewport.width, height: baseViewport.height };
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
    paper.appendChild(canvas);
    if (!isCurrentRequest()) return false;
    elements.pdfPreviewMount.replaceChildren(paper);
    state.pdfPaper = paper;
    attachDropHandlers(paper, requestedPageIndex);
    const layer = document.createElement('div');
    layer.className = 'signature-layer';
    paper.appendChild(layer);
    const canvasRenderStartedAt = performance.now();
    await page.render({
      canvasContext: context,
      viewport,
      transform: [pixelRatio, 0, 0, pixelRatio, 0, 0],
      background: '#ffffff',
    }).promise;
    if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-canvas-render-done elapsed_ms=${elapsedOfficeDiagnosticMs(canvasRenderStartedAt)} page=${pageNumber} pixel_width=${canvas.width} pixel_height=${canvas.height}`);
    if (!isCurrentRequest()) return false;

    state.renderedPdfPageIndex = requestedPageIndex;
    if (!elements.pdfPreviewMount.hidden) {
      const hasSelectedCell = Boolean(state.selectedCellAnchor || getSelectedConditionCellAnchor());
      const needsCellOverlay = state.cellSelectionMode || state.conditionCellSelectionMode || hasSelectedCell;
      if (needsCellOverlay) {
        try {
          const guide = state.pdfCellGuide || await ensurePdfCellGuideReady();
          if (guide) await ensurePdfCellGuidePageMap(requestedPageIndex, guide);
          if (!isCurrentRequest()) return false;
          if (!renderPdfCellSelectionOverlay() && (state.cellSelectionMode || state.conditionCellSelectionMode)) {
            showToast(PDF_CELL_OVERLAY_UNAVAILABLE, 'error');
          }
        } catch (error) {
          if (state.cellSelectionMode || state.conditionCellSelectionMode) {
            showToast(error?.message || PDF_CELL_OVERLAY_UNAVAILABLE, 'error');
          }
        }
      } else {
        removePdfCellSelectionOverlay();
      }
      renderPlacementOverlays(paper);
    }
    return true;
  } finally {
    if (requestId === state.pdfPageRenderRequestId) {
      state.pdfPageRendering = false;
      updatePreviewControls();
      updateTableAnchorControls();
      updatePlacementTools();
    }
  }
}


async function renderDocxStructure(file, token, diagnosticId) {
  const editableFile = await getEditableWordFile(file, { diagnosticId });
  const buffer = await editableFile.arrayBuffer();
  if (token !== state.renderToken) return false;
  removePdfCellSelectionOverlay();
  elements.pdfPreviewMount.hidden = true;
  elements.docxPreviewMount.hidden = false;
  elements.docxPreviewMount.classList.add('preview-measurement');
  elements.docxPreviewMount.setAttribute('aria-hidden', 'true');
  elements.docxPreviewMount.inert = true;
  elements.docxPreviewMount.replaceChildren();
  elements.docxStyles.replaceChildren();
  const renderStartedAt = performance.now();
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=structure-model-start bytes=${buffer.byteLength}`);
  await renderAsync(buffer, elements.docxPreviewMount, elements.docxStyles, {
    breakPages: true,
    ignoreLastRenderedPageBreak: false,
    ignoreWidth: false,
    ignoreHeight: false,
    experimental: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
  });
  if (token !== state.renderToken) return false;
  if (elements.docxPreviewMount.querySelector('.docx-tab-stop')) {
    await new Promise((resolve) => setTimeout(resolve, DOCX_TAB_STOP_LAYOUT_DELAY_MS));
  }
  if (token !== state.renderToken) return false;
  state.docxPages = Array.from(elements.docxPreviewMount.querySelectorAll('section.docx'));
  const previousZoom = elements.docxPreviewMount.style.zoom;
  elements.docxPreviewMount.style.zoom = '1';
  mapPreviewTableCells();
  state.docxPageSizes = state.docxPages.map((page) => {
    page.hidden = false;
    const rect = page.getBoundingClientRect();
    const nominalPageHeight = Number.parseFloat(getComputedStyle(page).minHeight);
    let contentHeight = Math.max(rect.height, page.scrollHeight);
    for (const content of page.querySelectorAll('article, table, tr, td, th, p')) {
      const contentRect = content.getBoundingClientRect();
      if (contentRect.height) contentHeight = Math.max(contentHeight, contentRect.bottom - rect.top);
    }
    return {
      width: rect.width,
      height: Number.isFinite(nominalPageHeight) && nominalPageHeight > 0 ? nominalPageHeight : rect.height,
      contentHeight,
    };
  });
  elements.docxPreviewMount.style.zoom = String(state.zoom || Number(previousZoom) || 1);
  elements.docxPreviewMount.hidden = true;
  elements.docxPreviewMount.classList.remove('preview-measurement');
  elements.docxPreviewMount.setAttribute('aria-hidden', 'true');
  elements.docxPreviewMount.inert = true;
  if (diagnosticId) logOfficeDiagnostic(diagnosticId, `client=preview stage=structure-model-ready elapsed_ms=${elapsedOfficeDiagnosticMs(renderStartedAt)} section_count=${state.docxPages.length} page_sizes=${state.docxPageSizes.map((page) => `${Math.round(page.height)}:${Math.round(page.contentHeight)}`).join(',')}`);
  return true;
}

async function upgradePreviewToPdf(buffer, filename, token, controller, engine, diagnosticId) {
  const upgradeStartedAt = performance.now();
  let timeout;
  logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-upgrade-start engine=${engine} timeout_ms=${PREVIEW_PDF_TIMEOUT_MS} input_bytes=${buffer.byteLength}`);
  try {
    timeout = setTimeout(() => {
      controller.abort(Object.assign(
        new Error(`Предпросмотр PDF не подготовлен за ${PREVIEW_PDF_TIMEOUT_MS / 1000} секунд.`),
        { name: 'TimeoutError' },
      ));
    }, PREVIEW_PDF_TIMEOUT_MS);
    const pdf = await convertToPdf(buffer, filename, { signal: controller.signal, engine, diagnosticId });
    if (timeout) clearTimeout(timeout);
    timeout = null;
    if (controller.signal.aborted || token !== state.renderToken) return false;
    const rendered = await renderPdfDocument(pdf, token, engine, diagnosticId);
    if (!rendered || token !== state.renderToken) return false;
    logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-upgrade-done elapsed_ms=${elapsedOfficeDiagnosticMs(upgradeStartedAt)}`);
    return true;
  } catch (error) {
    if (token === state.renderToken) {
      const timedOut = controller.signal.reason?.name === 'TimeoutError';
      logOfficeDiagnostic(diagnosticId, `client=preview stage=pdf-upgrade-failed elapsed_ms=${elapsedOfficeDiagnosticMs(upgradeStartedAt)} timed_out=${timedOut} error_name=${error?.name || 'Error'}`);
    }
    throw error;
  } finally {
    if (timeout) clearTimeout(timeout);
    if (state.previewController === controller) state.previewController = null;
  }
}

async function loadPreview(file) {
  const engine = state.pdfEngine;
  const diagnosticId = createOfficeDiagnosticId('preview');
  state.pdfPreviewDiagnosticId = diagnosticId;
  const previewStartedAt = performance.now();
  logOfficeDiagnostic(diagnosticId, `client=preview stage=preview-start format=${extensionOf(file) || 'unknown'} engine=${engine || 'none'}`);
  state.previewController?.abort();
  state.previewController = null;
  state.cellSelectionRequestId += 1;
  state.cellSelectionPreparing = false;
  resetPdfCellGuide();
  state.renderToken += 1;
  const token = state.renderToken;
  state.pdfPageRenderRequestId += 1;
  state.pdfPageRendering = false;
  state.renderedPdfPageIndex = -1;
  state.previewLoading = true;
  state.pdfPreviewLoading = false;
  state.cellSelectionMode = false;
  state.conditionCellSelectionMode = false;
  state.tableTargetMappingError = null;
  state.previewMode = null;
  state.previewEditableFile = null;
  state.wordAnalysis = null;
  removePdfCellSelectionOverlay();
  state.pdfDocument = null;
  state.pdfPageSize = null;
  state.pdfPaper = null;
  state.docxPages = [];
  state.docxPageSizes = [];
  setPreviewStatus('');
  elements.previewError.hidden = true;
  elements.previewLoading.hidden = false;
  elements.previewHost.hidden = true;
  elements.emptyState.hidden = true;
  elements.noDocxState.hidden = true;
  elements.docxPreviewMount.replaceChildren();
  elements.pdfPreviewMount.replaceChildren();
  elements.docxStyles.replaceChildren();
  elements.docxPreviewMount.hidden = true;
  elements.docxPreviewMount.classList.remove('preview-measurement');
  elements.docxPreviewMount.removeAttribute('aria-hidden');
  elements.docxPreviewMount.inert = false;
  elements.pdfPreviewMount.hidden = true;
  elements.sampleSelect.title = relativePath(file);
  let analysisReady = false;
  try {
    if (extensionOf(file) !== 'docx') {
      const previewReady = await ensureSelectedWordConversionAvailable(token);
      if (!previewReady || token !== state.renderToken) return;
    }
    const { analysis, buffer, editableFile } = await getWordAnalysis(file, diagnosticId, engine);
    if (token !== state.renderToken) return;
    analysisReady = true;
    logOfficeDiagnostic(diagnosticId, `client=preview stage=analysis-ready elapsed_ms=${elapsedOfficeDiagnosticMs(previewStartedAt)} docx_bytes=${buffer.byteLength}`);
    state.wordAnalysis = analysis;
    state.previewEditableFile = editableFile;
    state.pageIndex = 0;
    elements.previewHost.hidden = false;

    try {
      const structureReady = await renderDocxStructure(editableFile, token, diagnosticId);
      if (token !== state.renderToken) return;
      if (!structureReady || !state.docxPages.length) {
        throw new Error('Не удалось подготовить структуру таблиц DOCX.');
      }
    } catch (structureError) {
      if (token !== state.renderToken) return;
      logOfficeDiagnostic(diagnosticId, `client=preview stage=table-overlay-model-unavailable error_name=${structureError?.name || 'Error'}`);
      state.docxPages = [];
      state.docxPageSizes = [];
      elements.docxPreviewMount.replaceChildren();
      elements.docxPreviewMount.hidden = true;
      if (state.wordAnalysis.tables?.length) {
        state.tableTargetMappingError = 'Не удалось подготовить слой выбора ячеек таблицы. Перезагрузите образец или выберите размещение на странице.';
      }
    }
    if (token !== state.renderToken) return;
    state.docxPages.forEach((page, index) => attachDropHandlers(page, index));
    state.previewLoading = false;
    elements.previewLoading.hidden = true;
    elements.previewHost.hidden = false;
    elements.previewError.hidden = true;
    const rendered = activateDocxPreview();
    if (!rendered || token !== state.renderToken) return;
    let enginePdfReady = false;
    if (engine && isLocalAppOrigin()) {
      try {
        const conversionReady = await ensureSelectedPdfPreviewAvailable(token);
        if (token !== state.renderToken) return;
        if (conversionReady) enginePdfReady = await activatePdfPreview();
        if (token !== state.renderToken) return;
      } catch (error) {
        if (token !== state.renderToken) return;
        logOfficeDiagnostic(diagnosticId, `client=preview stage=engine-pdf-preview-failed error_name=${error?.name || 'Error'}`);
        activateDocxPreview();
        setPreviewStatus(
          `${previewEngineLabel(engine)} · DOCX-резерв`,
          `Не удалось подготовить PDF-предпросмотр выбранным движком: ${error.message || 'ошибка конвертации.'} Показан структурный DOCX-предпросмотр; он может отличаться от Word/Writer.`,
        );
      }
    }
    if (enginePdfReady && state.previewMode === 'pdf') {
      setPreviewStatus(
        `${previewEngineLabel(engine)} · PDF`,
        `PDF-страница подготовлена в ${pdfEngineLabel(engine)}; браузер показывает результат конвертации, а не интерфейс Word. Структура DOCX сохранена для точного выбора таблиц; исходный документ не заменяется.`,
      );
    }
    updatePreviewControls();
    updateTableAnchorControls();
    updatePlacementTools();
    updateProcessButton();
    logOfficeDiagnostic(diagnosticId, `client=preview stage=preview-ready elapsed_ms=${elapsedOfficeDiagnosticMs(previewStartedAt)} preview_mode=${state.previewMode || 'docx'} engine=${engine || 'none'} page_count=${state.previewPageCount}`);
  } catch (error) {
    if (token !== state.renderToken) return;
    logOfficeDiagnostic(diagnosticId, `client=preview stage=preview-failed elapsed_ms=${elapsedOfficeDiagnosticMs(previewStartedAt)} error_name=${error?.name || 'Error'}`);
    state.previewLoading = false;
    state.pdfPreviewLoading = false;
    state.pdfPageRendering = false;
    state.renderedPdfPageIndex = -1;
    state.previewMode = null;
    state.previewEditableFile = null;
    state.pdfDocument = null;
      state.pdfPageSize = null;
    state.pdfPaper = null;
    state.docxPages = [];
    state.docxPageSizes = [];
    elements.previewLoading.hidden = true;
    elements.previewHost.hidden = true;
    elements.pdfPreviewMount.hidden = true;
    elements.pdfPreviewMount.replaceChildren();
    elements.docxPreviewMount.hidden = true;
    elements.docxPreviewMount.replaceChildren();
    elements.previewError.hidden = false;
    const previewUnavailableReason = extensionOf(file) === 'docx' ? '' : getSelectedWordConversionUnavailableReason();
    elements.previewErrorTitle.textContent = previewUnavailableReason
      ? 'DOC/ODT-конвертация недоступна'
      : analysisReady
        ? 'Не удалось показать предпросмотр DOCX'
        : 'Не удалось открыть документ';
    elements.previewErrorText.textContent = analysisReady
      ? error?.message || 'Не удалось отобразить структуру DOCX в браузере.'
      : `${relativePath(file)}: ${error?.message || 'Проверьте, что файл не повреждён и имеет формат DOC, DOCX или ODT.'}`;
    console.error(`Не удалось открыть DOCX-предпросмотр «${relativePath(file)}»:`, error);
    setPreviewStatus('');
    updatePreviewControls();
    updateTableAnchorControls();
    updatePlacementTools();
    updateProcessButton();
  } finally {
    if (token === state.renderToken && state.previewLoading) {
      state.previewLoading = false;
      elements.previewLoading.hidden = true;
      updatePreviewControls();
      updateTableAnchorControls();
      updatePlaceImageButton();
    }
  }
}

function changePage(nextPage) {
  const target = Math.max(0, Math.min(state.previewPageCount - 1, nextPage));
  if (target === state.pageIndex) return;
  state.pageIndex = target;
  state.selectedPlacementId = null;
  if (state.previewMode === 'pdf') {
    renderCurrentPdfPage(state.renderToken).catch((error) => showToast(error.message, 'error'));
  } else if (state.previewMode === 'docx') {
    state.docxPages.forEach((page, index) => { page.hidden = index !== target; });
    refreshCellAnchorClasses();
    renderPlacementOverlays();
  }
  updatePreviewControls();
  updatePlacementTools();
}

function changeZoom(delta) {
  state.zoom = Math.max(0.55, Math.min(1.3, Math.round((state.zoom + delta) * 100) / 100));
  elements.zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;
  if (state.previewMode === 'pdf') {
    renderCurrentPdfPage(state.renderToken).catch((error) => showToast(error.message, 'error'));
  } else if (state.previewMode === 'docx') {
    elements.docxPreviewMount.style.zoom = String(state.zoom);
    renderPlacementOverlays();
  }
  updatePreviewControls();
}

async function checkAndUnblockOfficeFiles() {
  if (state.markOfWebChecking || state.processing || state.copyingFailedFiles || !state.sourceFiles.length) return;
  if (!isLocalAppOrigin() || !state.capabilities.markOfWebUnblock) {
    showToast('Проверка доступна только в локальном приложении для Windows.', 'error');
    return;
  }

  state.markOfWebChecking = true;
  state.markOfWebStatus = state.sourceFolderPath
    ? 'Проверяем исходные файлы в уже выбранной папке…'
    : 'Откроется системное окно для выбора исходной папки.';
  state.markOfWebStatusError = false;
  syncBusyControls();
  try {
    const response = await fetch('/api/unblock-office-files', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        rootName: state.rootName,
        rootPath: state.sourceFolderPath,
        files: state.sourceFiles.map((file) => ({ path: relativePath(file), size: file.size, lastModified: file.lastModified })),
      }),
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(result.error || `Проверка не выполнена (${response.status}).`);

    const missingNote = result.missingCount ? ` Не совпало с выбранной папкой: ${result.missingCount}.` : '';
    if (result.status === 'unblocked') {
      state.markOfWebStatus = `Разблокировано файлов: ${result.unblockedCount}.${missingNote}`;
      state.markOfWebStatusError = result.failedCount > 0 || result.missingCount > 0;
    } else if (result.status === 'partial') {
      state.markOfWebStatus = `Разблокировано файлов: ${result.unblockedCount}; не удалось: ${result.failedCount}.${missingNote}`;
      state.markOfWebStatusError = true;
    } else if (result.status === 'none') {
      state.markOfWebStatus = result.missingCount
        ? `Разблокировано файлов: 0. Отметка не найдена у совпавших файлов.${missingNote}`
        : 'Разблокировано файлов: 0. У выбранных файлов интернет-отметка не найдена.';
      state.markOfWebStatusError = result.missingCount > 0;
    } else if (result.status === 'cancelled') {
      state.markOfWebStatus = 'Выбор папки отменён; файлы не изменены.';
      state.markOfWebStatusError = false;
    } else if (result.status === 'folder-mismatch') {
      state.markOfWebStatus = `Выбрана папка «${result.rootName || 'другая'}», а в приложении — «${state.rootName}». Ничего не изменено.`;
      state.markOfWebStatusError = true;
    } else if (result.status === 'empty') {
      state.markOfWebStatus = 'Разблокировано файлов: 0. В выбранной папке нет совпавших поддерживаемых файлов.';
      state.markOfWebStatusError = true;
    } else {
      throw new Error(result.message || 'Не удалось проверить отметку Windows.');
    }
    showToast(state.markOfWebStatus, state.markOfWebStatusError ? 'error' : 'info');
  } catch (error) {
    state.markOfWebStatus = `Проверка не выполнена: ${error.message || 'ошибка локальной службы.'}`;
    state.markOfWebStatusError = true;
    showToast(state.markOfWebStatus, 'error');
  } finally {
    state.markOfWebChecking = false;
    syncBusyControls();
  }
}

function processSourceFolder(files, sourceFolderPath = '') {
  if (state.processing || state.copyingFailedFiles) return;
  state.folderSelected = true;
  state.sourceFolderPath = typeof sourceFolderPath === 'string' ? sourceFolderPath : '';
  state.sourceFiles = files.filter(isSupportedDocument).sort((a, b) => {
    const aPath = a.webkitRelativePath || a.name;
    const bPath = b.webkitRelativePath || b.name;
    return aPath.localeCompare(bPath, 'ru');
  });
  state.wordFiles = state.sourceFiles.filter((file) => WORD_DOCUMENT_EXTENSIONS.includes(extensionOf(file)));
  state.powerPointFiles = state.sourceFiles.filter((file) => PRESENTATION_EXTENSIONS.includes(extensionOf(file)));
  state.rootName = files.find((file) => file.webkitRelativePath)?.webkitRelativePath.split('/')[0] || 'Выбранная папка';
  state.markOfWebStatus = '';
  state.markOfWebStatusError = false;
  state.placements = [];
  state.placementSourceFiles.clear();
  state.previewAssetByPlacement.clear();
  state.selectedPlacementId = null;
  state.cellSelectionMode = false;
  state.conditionCellSelectionMode = false;
  state.selectedCellAnchor = null;
  state.tableTargetMappingError = null;
  state.lastZipBlob = null;
  state.lastResult = null;
  state.failedFileCopies = [];
  state.pdfEditorItems = [];
  renderPdfEditorOptions();
  elements.resultsPanel.hidden = true;
  elements.downloadAgainButton.hidden = true;
  updateFailedFileCopyActions();
  renderFolderSummary();
  renderSampleSelect();
  if (state.wordFiles.length) {
    elements.emptyState.hidden = true;
    elements.noDocxState.hidden = true;
    const sampleFile = state.wordFiles.find((file) => extensionOf(file) === 'docx') || state.wordFiles[0];
    setSampleFile(sampleFile);
  } else {
    state.previewController?.abort();
    state.previewController = null;
    state.cellSelectionRequestId += 1;
    state.cellSelectionPreparing = false;
    resetPdfCellGuide();
    state.renderToken += 1;
    state.pdfPageRenderRequestId += 1;
    state.previewLoading = false;
    state.pdfPageRendering = false;
    state.sampleFile = null;
    state.previewEditableFile = null;
    state.wordAnalysis = null;
    state.pdfPreviewLoading = false;
    state.previewMode = null;
    state.previewPageCount = 1;
    removePdfCellSelectionOverlay();
    state.docxPages = [];
    state.docxPageSizes = [];
    state.pdfDocument = null;
      state.pdfPageSize = null;
    elements.previewHost.hidden = true;
    elements.previewLoading.hidden = true;
    elements.previewError.hidden = true;
    elements.emptyState.hidden = true;
    elements.noDocxState.hidden = false;
    setPreviewStatus('');
  }
  updatePreviewControls();
  updatePlacementTools();
  updateProcessButton();
  if (!state.sourceFiles.length) showToast('В папке не найдены DOC, DOCX, ODT, PPT, PPTX или ODP.', 'error');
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

function syncBusyControls() {
  const busy = state.processing || state.copyingFailedFiles || state.markOfWebChecking || state.conditionValuesScanRunning;
  elements.chooseFolderButton.disabled = busy;
  elements.changeFolderButton.disabled = busy;
  elements.emptyChooseFolderButton.disabled = busy;
  elements.folderInput.disabled = busy;
  elements.addImagesButton.disabled = busy;
  elements.imageInput.disabled = busy;
  elements.sampleSelect.disabled = busy || state.wordFiles.length === 0;
  elements.pdfEngineSelect.disabled = busy || state.capabilitiesLoading
    || (!isPdfEngineAvailable('libreoffice') && !isPdfEngineAvailable('word') && !isPdfEngineAvailable('powerpoint'));
  elements.wordPdfOption.disabled = busy || state.capabilitiesLoading || !hasWordPdfEngine();
  elements.powerPointPdfOption.disabled = busy || state.capabilitiesLoading || !canCreatePresentationPdf();
  elements.keepDocxOption.disabled = busy;
  elements.cellFallbackOption.disabled = busy;
  updateDirectSaveOption();
  updateFailedFileCopyActions();
  elements.previewHost.style.pointerEvents = busy ? 'none' : '';
  elements.assetList.classList.toggle('locked', busy);
  elements.placementWidth.disabled = busy;
  elements.deletePlacementButton.disabled = busy;
  elements.placementSelect.disabled = busy;
  elements.placementModeSelect.disabled = busy;
  elements.placementConditionSettingsButton.disabled = busy;
  elements.addPlacementRuleButton.disabled = busy;
  elements.placementFallbackAsset.disabled = busy;
  updatePreviewControls();
  updateTableAnchorControls();
  updateMarkOfWebControls();
  updateProcessButton();
  renderPdfEditorOptions();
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
  syncBusyControls();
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
  const item = document.createElement('li');
  item.className = status;
  const marker = document.createElement('span');
  marker.className = 'result-status';
  marker.textContent = status === 'error' ? '×' : status === 'warning' ? '!' : '✓';
  const label = document.createElement('span');
  label.className = 'result-name';
  label.textContent = message ? `${name} — ${message}` : name;
  item.append(marker, label);
  elements.resultList.appendChild(item);
}

function outputPathFor(file) {
  return relativePath(file).replace(/^\/+/, '');
}

function wordCopyPathFor(file) {
  return wordDocxOutputPath(outputPathFor(file));
}

function siblingPdfPath(file) {
  return siblingPdfOutputPath(outputPathFor(file));
}

function powerPointPdfPath(file) {
  return presentationPdfOutputPath(outputPathFor(file));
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

async function reserveOutputFilePath(outputDirectory, usedPaths, requestedPath, label = 'копия') {
  if (outputDirectory.directoryId) {
    return window.docxSignDesktop.reserveOutputPath(outputDirectory.directoryId, requestedPath, label);
  }
  return reserveUniqueFilePathInDirectory(outputDirectory.handle, usedPaths, requestedPath, label);
}

async function writeOutputFileToSelectedDirectory(outputDirectory, relativePath, bytes) {
  if (outputDirectory.directoryId) {
    await window.docxSignDesktop.writeOutputFile(outputDirectory.directoryId, relativePath, bytes);
    return;
  }
  await writeFileToDirectory(outputDirectory.handle, relativePath, bytes);
}

async function readOutputFileFromSelectedDirectory(outputDirectoryId, directoryHandle, relativePath) {
  const parts = String(relativePath || '').replace(/\\/g, '/').split('/');
  if (!parts.length || parts.some((part) => !part || part === '.' || part === '..')) {
    throw new Error('Некорректный путь PDF в папке результатов.');
  }
  if (outputDirectoryId) {
    return new Uint8Array(await window.docxSignDesktop.readOutputFile(outputDirectoryId, parts.join('/')));
  }
  let directory = directoryHandle;
  for (const part of parts.slice(0, -1)) directory = await directory.getDirectoryHandle(part);
  const handle = await directory.getFileHandle(parts.at(-1));
  return new Uint8Array(await (await handle.getFile()).arrayBuffer());
}

async function selectOutputDirectory() {
  let selection;
  if (desktopApp) {
    selection = await window.docxSignDesktop.selectOutputDirectory();
    if (!selection) return;
    state.outputDirectoryHandle = null;
    state.outputDirectoryId = selection.directoryId;
    state.outputDirectoryPath = selection.path;
    state.outputDirectoryName = selection.name;
  } else {
    const handle = await window.showDirectoryPicker({ mode: 'readwrite' });
    state.outputDirectoryHandle = handle;
    state.outputDirectoryId = '';
    state.outputDirectoryPath = '';
    state.outputDirectoryName = handle.name;
    selection = { name: handle.name };
  }
  elements.directSaveOption.checked = true;
  invalidateResults();
  updateDirectSaveOption();
  updateProcessButton();
  showToast(desktopApp
    ? `Папка сохранения выбрана: ${selection.path}`
    : `Папка сохранения выбрана: «${selection.name}».`);
}

async function copyFailedFilesToDirectory() {
  if (state.processing || state.copyingFailedFiles || !state.failedFileCopies.length) return;
  if (!supportsDirectFolderSave()) {
    showToast(desktopApp
      ? 'Выбор папки недоступен в этом окне приложения.'
      : 'Выбор папки доступен в Chrome/Edge по HTTPS или localhost.', 'error');
    return;
  }

  const candidates = state.failedFileCopies;
  state.copyingFailedFiles = true;
  syncBusyControls();
  let directory;
  try {
    directory = await window.showDirectoryPicker({ mode: 'readwrite' });
  } catch (error) {
    state.copyingFailedFiles = false;
    syncBusyControls();
    if (error.name !== 'AbortError') {
      showToast(`Не удалось выбрать папку: ${error.message || (desktopApp ? 'проверьте разрешения системы.' : 'проверьте разрешения браузера.')}`, 'error');
    }
    return;
  }

  let copyResult;
  try {
    copyResult = await copyFilesToDirectory(directory, candidates, {
      onProgress: (candidate, index, total) => {
        elements.failedFileCopyNote.textContent = `Копируется ${index} из ${total}: ${candidate.path}`;
      },
    });
    state.failedFileCopies = copyResult.failed.map(({ source }) => source);
  } catch (error) {
    showToast(`Не удалось скопировать исходные файлы: ${error.message || 'ошибка записи.'}`, 'error');
  } finally {
    state.copyingFailedFiles = false;
    syncBusyControls();
  }

  if (!copyResult) return;
  if (copyResult.failed.length) {
    const firstError = copyResult.failed[0];
    showToast(
      `Скопировано ${copyResult.copied.length} из ${candidates.length}. Не удалось: ${firstError.source.path} — ${firstError.error.message || 'ошибка копирования.'}`,
      'error',
    );
  } else {
    showToast(`Скопировано файлов: ${copyResult.copied.length}. Структура подпапок сохранена внутри «${directory.name}».`);
  }
}

async function convertFileToPdfBytes(input, name, engine = state.pdfEngine) {
  const controller = new AbortController();
  state.currentPdfController = controller;
  try {
    const pdfBlob = await convertToPdf(input, name, { signal: controller.signal, engine });
    return new Uint8Array(await pdfBlob.arrayBuffer());
  } finally {
    if (state.currentPdfController === controller) state.currentPdfController = null;
  }
}

async function convertFilesToPdfBatch(jobs) {
  requireSelectedConversionEngine();
  const controller = new AbortController();
  state.currentPdfController = controller;
  const requestZip = new JSZip();
  const ids = jobs.map((job, index) => String(index).padStart(4, '0'));
  const diagnosticId = createOfficeDiagnosticId('pdf-batch');
  const batchStartedAt = performance.now();
  const inputBytes = jobs.reduce((total, job) => total + job.bytes.byteLength, 0);
  let diagnosticStage = 'request-zip-build';
  logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=batch-start engine=${state.pdfEngine} file_count=${jobs.length} input_bytes=${inputBytes}`);
  try {
    const requestZipStartedAt = performance.now();
    jobs.forEach((job, index) => {
      const extension = extensionOf(job.file);
      requestZip.file(`${ids[index]}.${extension}`, job.bytes, { compression: 'STORE' });
    });
    const requestBody = await requestZip.generateAsync({ type: 'uint8array', compression: 'STORE' });
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=request-zip-done elapsed_ms=${elapsedOfficeDiagnosticMs(requestZipStartedAt)} zip_bytes=${requestBody.byteLength}`);

    diagnosticStage = 'request';
    const requestStartedAt = performance.now();
    const response = await fetch(`/api/convert-to-pdf-batch?engine=${encodeURIComponent(state.pdfEngine)}`, {
      method: 'POST',
      headers: {
        'content-type': 'application/zip',
        'x-docx-sign-diagnostic-id': diagnosticId,
      },
      body: requestBody,
      signal: controller.signal,
    });
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=response-headers elapsed_ms=${elapsedOfficeDiagnosticMs(requestStartedAt)} status=${response.status} engine=${response.headers.get('x-conversion-engine') || 'unknown'} content_length=${response.headers.get('content-length') || 'unknown'}`);
    if (!response.ok) {
      const payload = await response.json().catch(() => ({}));
      logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=request-rejected status=${response.status}`);
      throw new Error(payload.error || `Не удалось создать PDF-пакет (${response.status}).`);
    }

    diagnosticStage = 'response-body-read';
    const responseBodyStartedAt = performance.now();
    const responseBody = await response.arrayBuffer();
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=response-body-done elapsed_ms=${elapsedOfficeDiagnosticMs(responseBodyStartedAt)} zip_bytes=${responseBody.byteLength}`);

    diagnosticStage = 'output-zip-load';
    const outputZipStartedAt = performance.now();
    const resultZip = await JSZip.loadAsync(responseBody);
    const outputEntries = Object.values(resultZip.files).filter((entry) => !entry.dir);
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=output-zip-load-done elapsed_ms=${elapsedOfficeDiagnosticMs(outputZipStartedAt)} entry_count=${outputEntries.length}`);
    const manifestFile = resultZip.file('manifest.json');
    if (!manifestFile) throw new Error('Сервер не вернул отчёт PDF-пакета.');
    const manifestStartedAt = performance.now();
    const manifest = JSON.parse(await manifestFile.async('string'));
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=manifest-parse-done elapsed_ms=${elapsedOfficeDiagnosticMs(manifestStartedAt)}`);

    diagnosticStage = 'pdf-extract';
    const extractionStartedAt = performance.now();
    const results = [];
    for (let index = 0; index < jobs.length; index += 1) {
      const id = ids[index];
      const record = manifest.files?.[id];
      const pdfFile = resultZip.file(`${id}.pdf`);
      if (record?.ok && pdfFile) {
        const pdfBytes = await pdfFile.async('uint8array');
        results.push({ job: jobs[index], bytes: pdfBytes, error: null });
        logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=pdf-extract-done file=${id} ok=true pdf_bytes=${pdfBytes.byteLength}`);
      } else {
        results.push({ job: jobs[index], bytes: null, error: record?.error || 'Выбранный PDF-движок не создал PDF для этого файла.' });
        logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=pdf-extract-done file=${id} ok=false pdf_bytes=0`);
      }
    }
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=batch-results-done elapsed_ms=${elapsedOfficeDiagnosticMs(extractionStartedAt)} total_ms=${elapsedOfficeDiagnosticMs(batchStartedAt)} success_count=${results.filter((result) => result.bytes).length} failure_count=${results.filter((result) => !result.bytes).length}`);
    return results;
  } catch (error) {
    logOfficeDiagnostic(diagnosticId, `client=pdf-batch stage=failed failed_stage=${diagnosticStage} elapsed_ms=${elapsedOfficeDiagnosticMs(batchStartedAt)} error_name=${error.name || 'Error'}`);
    throw error;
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

function allPdfEditorItems() {
  return [...state.pdfEditorItems, ...state.pdfEditorExternalItems];
}

function getPdfEditorItem(itemId) {
  return allPdfEditorItems().find((item) => item.id === itemId) || null;
}

function pdfEditorItemAvailable(item) {
  if (item?.kind === 'external') return Boolean(item.fileHandle || item.file);
  if (item?.storage === 'archive') return Boolean(state.lastZipBlob);
  if (item?.storage === 'directory') return Boolean(item.directoryHandle || item.directoryId);
  return false;
}

function renderPdfEditorOptions() {
  if (!elements.pdfEditorSelect) return;
  const previous = elements.pdfEditorSelect.value;
  elements.pdfEditorSelect.replaceChildren();
  const placeholder = document.createElement('option');
  placeholder.value = '';
  placeholder.textContent = 'Выберите PDF для редактирования';
  elements.pdfEditorSelect.appendChild(placeholder);

  for (const [label, items] of [
    ['Подходящие PDF текущей обработки', state.pdfEditorItems],
    ['PDF, выбранные с диска', state.pdfEditorExternalItems],
  ]) {
    if (!items.length) continue;
    const group = document.createElement('optgroup');
    group.label = label;
    for (const item of items) {
      const option = document.createElement('option');
      option.value = item.id;
      option.textContent = item.label;
      option.title = item.label;
      group.appendChild(option);
    }
    elements.pdfEditorSelect.appendChild(group);
  }

  if (getPdfEditorItem(previous)) elements.pdfEditorSelect.value = previous;
  elements.pdfEditorOpenButton.disabled = state.processing || !pdfEditorItemAvailable(getPdfEditorItem(elements.pdfEditorSelect.value));
  elements.pdfEditorImportButton.disabled = state.processing || state.copyingFailedFiles;
  elements.pdfEditorButton.disabled = state.processing || state.copyingFailedFiles;
  const batchCount = state.pdfEditorItems.length;
  const externalCount = state.pdfEditorExternalItems.length;
  elements.pdfEditorSelectionStatus.textContent = batchCount || externalCount
    ? `В списке: подходящих PDF текущей обработки — ${batchCount}, выбранных с диска — ${externalCount}. ${state.pdfEditorItems.length ? 'В пакетных результатах доступны файлы с координатной вставкой или применённым файлом по умолчанию.' : ''}`
    : 'Подходящих PDF текущей обработки пока нет. Можно добавить готовый PDF с диска.';
}

async function readPdfEditorDirectoryFile(item) {
  return readOutputFileFromSelectedDirectory(item.directoryId, item.directoryHandle, item.path);
}

async function readPdfEditorItemBytes(item) {
  if (item.kind === 'external') {
    const file = item.fileHandle ? await item.fileHandle.getFile() : item.file;
    return new Uint8Array(await file.arrayBuffer());
  }
  if (item.storage === 'archive') {
    if (!state.lastZipBlob) throw new Error('ZIP-архив результата пока недоступен.');
    const archive = await JSZip.loadAsync(state.lastZipBlob);
    const file = archive.file(item.path);
    if (!file) throw new Error(`PDF «${item.path}» отсутствует в архиве результата.`);
    return file.async('uint8array');
  }
  if (item.storage === 'directory' && (item.directoryHandle || item.directoryId)) return readPdfEditorDirectoryFile(item);
  throw new Error('Не удалось определить место сохранения PDF.');
}

function pdfEditorCanReplace(item) {
  return item?.kind === 'batch'
    ? item.storage === 'archive' ? Boolean(state.lastZipBlob) : Boolean(item.directoryHandle || item.directoryId)
    : Boolean(item?.fileHandle && typeof item.fileHandle.createWritable === 'function');
}

function resolvePdfEditorSaveChoice(choice) {
  const resolve = state.pdfEditorSaveResolver;
  state.pdfEditorSaveResolver = null;
  if (elements.pdfEditorSaveDialog.open) elements.pdfEditorSaveDialog.close();
  resolve?.(choice);
}

function requestPdfEditorSaveChoice(item) {
  const canReplace = pdfEditorCanReplace(item);
  elements.pdfEditorSaveNote.textContent = canReplace
    ? item.kind === 'external'
      ? 'Сохранить отдельную копию или заменить выбранный PDF на диске?'
      : item.storage === 'archive'
        ? 'Сохранить отдельный PDF или заменить его внутри текущего ZIP и пересобрать архив?'
        : 'Сохранить отдельную копию в папке результатов или заменить там выбранный PDF?'
    : item.kind === 'external'
      ? 'Сейчас доступна только отдельная копия: браузер не предоставил доступ на запись к исходному PDF.'
      : 'Сейчас доступна только отдельная копия: не найдено место записи для выбранного PDF.';
  elements.pdfEditorReplaceButton.disabled = !canReplace;
  elements.pdfEditorReplaceButton.title = canReplace ? '' : 'Для замены нужен доступ на запись к исходному файлу.';
  return new Promise((resolve) => {
    state.pdfEditorSaveResolver = resolve;
    elements.pdfEditorSaveDialog.showModal();
  });
}

function getPdfEditorCopyFilename(filename) {
  const safeFilename = String(filename || 'Документ.pdf').split(/[\\/]/).at(-1) || 'Документ.pdf';
  const extensionIndex = safeFilename.toLowerCase().lastIndexOf('.pdf');
  const base = extensionIndex > 0 ? safeFilename.slice(0, extensionIndex) : safeFilename;
  return `${base} (PDF-редактор).pdf`;
}

async function savePdfEditorCopy(item, bytes) {
  const filename = getPdfEditorCopyFilename(item.path || item.file?.name || 'Документ.pdf');
  if (item.kind === 'batch' && item.storage === 'directory' && (item.directoryHandle || item.directoryId)) {
    const slash = String(item.path || '').lastIndexOf('/');
    const requestedPath = slash >= 0 ? `${item.path.slice(0, slash + 1)}${filename}` : filename;
    const outputDirectory = { directoryId: item.directoryId, handle: item.directoryHandle };
    const uniquePath = await reserveOutputFilePath(outputDirectory, new Set(), requestedPath, 'PDF-редактор');
    await writeOutputFileToSelectedDirectory(outputDirectory, uniquePath, bytes);
    return `Копия сохранена: ${uniquePath}`;
  }
  triggerDownload(new Blob([bytes], { type: 'application/pdf' }), filename);
  return `Скачивается отдельная копия «${filename}».`;
}

async function replacePdfEditorItem(item, bytes) {
  if (item.kind === 'external') {
    if (!item.fileHandle || typeof item.fileHandle.createWritable !== 'function') {
      throw new Error('Для замены внешнего PDF нужен доступ из системного окна выбора файла.');
    }
    if (typeof item.fileHandle.queryPermission === 'function') {
      let permission = await item.fileHandle.queryPermission({ mode: 'readwrite' });
      if (permission !== 'granted' && typeof item.fileHandle.requestPermission === 'function') {
        permission = await item.fileHandle.requestPermission({ mode: 'readwrite' });
      }
      if (permission !== 'granted') throw new Error('Браузер не предоставил разрешение на замену PDF.');
    }
    const writable = await item.fileHandle.createWritable();
    try {
      await writable.write(bytes);
      await writable.close();
    } catch (error) {
      if (typeof writable.abort === 'function') await writable.abort().catch(() => {});
      throw error;
    }
    return `PDF «${item.fileHandle.name}» заменён.`;
  }

  if (item.storage === 'directory' && (item.directoryHandle || item.directoryId)) {
    await writeOutputFileToSelectedDirectory({ directoryId: item.directoryId, handle: item.directoryHandle }, item.path, bytes);
    return `PDF «${item.path}» заменён в папке результатов.`;
  }
  if (item.storage === 'archive' && state.lastZipBlob) {
    const archive = await JSZip.loadAsync(state.lastZipBlob);
    if (!archive.file(item.path)) throw new Error(`PDF «${item.path}» отсутствует в архиве результата.`);
    archive.file(item.path, bytes, { binary: true });
    state.lastZipBlob = await archive.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    elements.downloadAgainButton.hidden = false;
    if (state.lastResult?.outputCount) {
      elements.resultsSummary.textContent = `${state.lastResult.outputCount} файлов, включая CSV-журнал · ${formatBytes(state.lastZipBlob.size)} · ZIP обновлён`;
    }
    triggerDownload(state.lastZipBlob, state.lastZipName || `Результат-${dateStamp()}.zip`);
    return 'PDF заменён в архиве; обновлённый ZIP отправлен на скачивание.';
  }
  throw new Error('Не удалось заменить PDF в результате.');
}

async function refreshPdfEditorWorkingCopy(editor, bytes, {
  addedImageId = '',
  selectedImageId = editor.selectedImageId,
  selectedImageMatch = null,
  dirty = true,
  status = '',
} = {}) {
  const nextBytes = new Uint8Array(bytes);
  let nextDocument = null;
  try {
    nextDocument = await pdfjsLib.getDocument({ data: new Uint8Array(nextBytes) }).promise;
    const { inspectPdfImages } = await loadPdfImageEditorModule();
    const allImages = await inspectPdfImages(nextBytes);
    if (state.pdfEditor !== editor) {
      await nextDocument.destroy().catch(() => {});
      return false;
    }
    if (addedImageId) {
      editor.addedImageIds.add(addedImageId);
      editor.item.editorImageIds ||= [];
      if (!editor.item.editorImageIds.includes(addedImageId)) editor.item.editorImageIds.push(addedImageId);
    }
    const images = filterPdfEditorImages(allImages, editor.item, { includeIds: [...editor.addedImageIds] });
    const previousDocument = editor.document;
    editor.renderToken = (editor.renderToken || 0) + 1;
    editor.bytes = nextBytes;
    editor.document = nextDocument;
    nextDocument = null;
    editor.allImages = allImages;
    editor.allImageCount = allImages.length;
    editor.images = images;
    editor.pageIndex = Math.min(editor.pageIndex, Math.max(0, editor.document.numPages - 1));
    const selectedByTransform = findPdfEditorImageByTransform(images, selectedImageMatch);
    const selected = selectedByTransform
      || images.find((image) => image.id === selectedImageId)
      || images.find((image) => image.pageIndex === editor.pageIndex)
      || images[0];
    editor.selectedImageId = selected?.id || '';
    editor.dirty = dirty;
    editor.pendingScale = 1;
    renderPdfEditorImageOptions();
    elements.pdfEditorStatus.textContent = status || (images.length
      ? dirty ? 'Изменения применены к предпросмотру PDF. Сохраните правки или продолжите редактирование.'
        : 'Правки сохранены. Можно продолжить редактировать изображения.'
      : allImages.length
        ? 'В PDF найдены изображения, но ни одно не подходит для редактирования в этой пакетной копии.'
        : 'В PDF нет поддерживаемых отдельных изображений. Можно добавить PNG или JPG.');
    await previousDocument?.destroy().catch(() => {});
    await renderPdfEditorPage();
    return true;
  } catch (error) {
    await nextDocument?.destroy().catch(() => {});
    throw error;
  }
}

async function runPdfEditorMutation(editor, createBytes, options = {}) {
  if (!editor || state.pdfEditor !== editor || editor.busy || editor.saving) return;
  editor.busy = true;
  updatePdfEditorControls();
  try {
    const result = await createBytes();
    if (state.pdfEditor !== editor || !result?.bytes) return;
    await refreshPdfEditorWorkingCopy(editor, result.bytes, {
      addedImageId: result.addedImageId || '',
      selectedImageId: result.selectedImageId || editor.selectedImageId,
      selectedImageMatch: result.selectedImageMatch || null,
      dirty: true,
      status: result.status || options.status || 'Изменение применено к предпросмотру PDF.',
    });
  } catch (error) {
    if (state.pdfEditor === editor) {
      renderPdfEditorImageBoxes();
      elements.pdfEditorStatus.textContent = error.message || 'Не удалось применить изменение к PDF.';
      showToast(error.message || 'Не удалось применить изменение к PDF.', 'error');
    }
  } finally {
    if (state.pdfEditor === editor) {
      editor.busy = false;
      updatePdfEditorControls();
    }
  }
}

function updatePdfEditorSaveButton() {
  const editor = state.pdfEditor;
  elements.pdfEditorSaveButton.disabled = !editor || !editor.dirty || editor.saving || editor.busy;
}

function updatePdfEditorControls() {
  const editor = state.pdfEditor;
  const selectedImage = editor?.images.find((image) => image.id === editor.selectedImageId) || null;
  const busy = !editor || editor.busy || editor.saving;
  elements.pdfEditorImageSelect.disabled = busy || editor.images.length === 0;
  elements.pdfEditorAddImageButton.disabled = busy || !editor.document;
  elements.pdfEditorDeleteImageButton.disabled = busy || !selectedImage;
  elements.pdfEditorScaleInput.disabled = busy || !selectedImage;
  if (!selectedImage || busy) {
    elements.pdfEditorScaleInput.value = '100';
    elements.pdfEditorScaleLabel.textContent = '100%';
  }
  updatePdfEditorPageControls();
  updatePdfEditorSaveButton();
}

function updatePdfEditorPageControls() {
  const editor = state.pdfEditor;
  if (!editor?.document) return;
  elements.pdfEditorPageLabel.textContent = `${editor.pageIndex + 1} / ${editor.document.numPages}`;
  elements.pdfEditorPreviousPageButton.disabled = editor.busy || editor.pageIndex <= 0;
  elements.pdfEditorNextPageButton.disabled = editor.busy || editor.pageIndex >= editor.document.numPages - 1;
}

function renderPdfEditorImageOptions() {
  const editor = state.pdfEditor;
  if (!editor) return;
  elements.pdfEditorImageSelect.replaceChildren();
  if (!editor.images.length) {
    const option = document.createElement('option');
    option.value = '';
    option.textContent = editor.allImageCount
      ? 'Нет подходящих изображений'
      : 'В этом PDF пока нет изображений';
    elements.pdfEditorImageSelect.appendChild(option);
  }
  editor.images.forEach((image, index) => {
    const option = document.createElement('option');
    option.value = image.id;
    const width = Math.round(Math.abs(image.bounds.x1 - image.bounds.x0));
    const height = Math.round(Math.abs(image.bounds.y1 - image.bounds.y0));
    option.textContent = `Страница ${image.pageIndex + 1} · изображение ${index + 1} · ${width} × ${height} pt`;
    elements.pdfEditorImageSelect.appendChild(option);
  });
  if (editor.selectedImageId && editor.images.some((image) => image.id === editor.selectedImageId)) {
    elements.pdfEditorImageSelect.value = editor.selectedImageId;
  } else if (editor.images.length) {
    editor.selectedImageId = editor.images[0].id;
    elements.pdfEditorImageSelect.value = editor.selectedImageId;
  }
  updatePdfEditorControls();
}

function getPdfEditorImagePdfBounds(image, { deltaX = 0, deltaY = 0, scale = 1 } = {}) {
  const centerX = (image.bounds.x0 + image.bounds.x1) / 2;
  const centerY = (image.bounds.y0 + image.bounds.y1) / 2;
  return {
    x0: centerX + (image.bounds.x0 - centerX) * scale + deltaX,
    y0: centerY + (image.bounds.y0 - centerY) * scale + deltaY,
    x1: centerX + (image.bounds.x1 - centerX) * scale + deltaX,
    y1: centerY + (image.bounds.y1 - centerY) * scale + deltaY,
  };
}

function isPdfEditorBoundsInside(inner, outer, tolerance = 0.1) {
  return inner.x0 >= outer.x0 - tolerance && inner.y0 >= outer.y0 - tolerance
    && inner.x1 <= outer.x1 + tolerance && inner.y1 <= outer.y1 + tolerance;
}

function getPdfEditorImageDisplayBounds(image, viewport, {
  deltaX = 0,
  deltaY = 0,
  scale = 1,
} = {}) {
  const centerX = (image.bounds.x0 + image.bounds.x1) / 2;
  const centerY = (image.bounds.y0 + image.bounds.y1) / 2;
  const corners = [
    [centerX + (image.bounds.x0 - centerX) * scale + deltaX, centerY + (image.bounds.y0 - centerY) * scale + deltaY],
    [centerX + (image.bounds.x0 - centerX) * scale + deltaX, centerY + (image.bounds.y1 - centerY) * scale + deltaY],
    [centerX + (image.bounds.x1 - centerX) * scale + deltaX, centerY + (image.bounds.y0 - centerY) * scale + deltaY],
    [centerX + (image.bounds.x1 - centerX) * scale + deltaX, centerY + (image.bounds.y1 - centerY) * scale + deltaY],
  ].map(([x, y]) => viewport.convertToViewportPoint(x, y));
  return {
    left: Math.min(...corners.map(([x]) => x)),
    top: Math.min(...corners.map(([, y]) => y)),
    width: Math.max(...corners.map(([x]) => x)) - Math.min(...corners.map(([x]) => x)),
    height: Math.max(...corners.map(([, y]) => y)) - Math.min(...corners.map(([, y]) => y)),
  };
}

function positionPdfEditorImageBox(box, image, viewport, transform = {}) {
  const bounds = getPdfEditorImageDisplayBounds(image, viewport, transform);
  box.style.left = `${bounds.left}px`;
  box.style.top = `${bounds.top}px`;
  box.style.width = `${Math.max(8, bounds.width)}px`;
  box.style.height = `${Math.max(8, bounds.height)}px`;
}

function previewPdfEditorScale() {
  const editor = state.pdfEditor;
  const image = editor?.images.find((item) => item.id === editor.selectedImageId);
  if (!editor?.imageLayer || !editor.viewport || !image) return;
  const scale = Number(elements.pdfEditorScaleInput.value) / 100;
  const box = editor.imageLayer.querySelector(`[data-pdf-image-id="${CSS.escape(image.id)}"]`);
  if (!box) return;
  positionPdfEditorImageBox(box, image, editor.viewport, { scale });
  elements.pdfEditorScaleLabel.textContent = `${Math.round(scale * 100)}%`;
  const width = Math.abs(image.bounds.x1 - image.bounds.x0) * scale;
  const height = Math.abs(image.bounds.y1 - image.bounds.y0) * scale;
  elements.pdfEditorStatus.textContent = `Предпросмотр размера: ${width.toFixed(1)} × ${height.toFixed(1)} pt. Отпустите ползунок, чтобы применить.`;
}

function commitPdfEditorScale() {
  const editor = state.pdfEditor;
  const image = editor?.images.find((item) => item.id === editor.selectedImageId);
  const scale = Number(elements.pdfEditorScaleInput.value) / 100;
  elements.pdfEditorScaleLabel.textContent = '100%';
  elements.pdfEditorScaleInput.value = '100';
  if (!editor || !image || !Number.isFinite(scale) || Math.abs(scale - 1) < 0.01) return;
  const targetBounds = getPdfEditorImagePdfBounds(image, { scale });
  const escapesClip = image.clipUnknown || (image.clipBounds && !isPdfEditorBoundsInside(targetBounds, image.clipBounds));
  void runPdfEditorMutation(editor, async () => {
    const { resizePdfImages } = await loadPdfImageEditorModule();
    return {
      bytes: await resizePdfImages(editor.bytes, [{ image, scaleX: scale, scaleY: scale }]),
      selectedImageId: image.id,
      selectedImageMatch: { pageIndex: image.pageIndex, resourceName: image.resourceName, bounds: targetBounds },
      status: `Изображение изменено: масштаб ${Math.round(scale * 100)}%.${escapesClip ? ' Оно перенесено поверх страницы, вне исходной маски.' : ''}`,
    };
  });
}

function commitPdfEditorTransform(editor, image, { deltaX = 0, deltaY = 0, scale = 1 } = {}) {
  if (Math.abs(deltaX) < 0.08 && Math.abs(deltaY) < 0.08 && Math.abs(scale - 1) < 0.01) {
    renderPdfEditorImageBoxes();
    return;
  }
  const targetBounds = getPdfEditorImagePdfBounds(image, { deltaX, deltaY, scale });
  const escapesClip = image.clipUnknown || (image.clipBounds && !isPdfEditorBoundsInside(targetBounds, image.clipBounds));
  void runPdfEditorMutation(editor, async () => {
    const { transformPdfImages } = await loadPdfImageEditorModule();
    return {
      bytes: await transformPdfImages(editor.bytes, [{ image, deltaX, deltaY, scaleX: scale, scaleY: scale }]),
      selectedImageId: image.id,
      selectedImageMatch: { pageIndex: image.pageIndex, resourceName: image.resourceName, bounds: targetBounds },
      status: scale === 1
        ? `Изображение перемещено на ${deltaX.toFixed(1)} × ${deltaY.toFixed(1)} pt.${escapesClip ? ' Оно перенесено поверх страницы, вне исходной маски.' : ''}`
        : `Изображение перемещено и изменено; масштаб ${Math.round(scale * 100)}%.${escapesClip ? ' Оно перенесено поверх страницы, вне исходной маски.' : ''}`,
    };
  });
}

function renderPdfEditorImageBoxes() {
  const editor = state.pdfEditor;
  if (!editor?.imageLayer || !editor.viewport) return;
  editor.imageLayer.replaceChildren();
  const pageImages = editor.images.filter((image) => image.pageIndex === editor.pageIndex);
  pageImages.forEach((image, index) => {
    const box = document.createElement('button');
    box.type = 'button';
    box.className = 'pdf-editor-image-box';
    box.dataset.pdfImageId = image.id;
    box.setAttribute('aria-label', `Изображение ${index + 1} на странице ${image.pageIndex + 1}; перетащите для перемещения, измените размер ползунком или за угловой маркер`);
    box.title = `Изображение ${index + 1} · перетащите для перемещения; измените размер ползунком или за угол`;
    positionPdfEditorImageBox(box, image, editor.viewport);
    box.classList.toggle('is-selected', image.id === editor.selectedImageId);
    const resizeHandle = document.createElement('span');
    resizeHandle.className = 'pdf-editor-image-resize-handle';
    resizeHandle.setAttribute('aria-hidden', 'true');
    box.appendChild(resizeHandle);
    box.addEventListener('pointerdown', (event) => {
      if (state.pdfEditor !== editor || editor.busy || editor.saving) return;
      event.preventDefault();
      event.stopPropagation();
      const resizing = Boolean(event.target.closest('.pdf-editor-image-resize-handle'));
      editor.selectedImageId = image.id;
      elements.pdfEditorImageSelect.value = image.id;
      updatePdfEditorControls();
      for (const other of editor.imageLayer.querySelectorAll('.pdf-editor-image-box')) {
        other.classList.toggle('is-selected', other.dataset.pdfImageId === image.id);
      }
      const paperRect = editor.paper.getBoundingClientRect();
      const viewport = editor.viewport;
      const displayBounds = getPdfEditorImageDisplayBounds(image, viewport);
      const start = viewport.convertToPdfPoint(event.clientX - paperRect.left, event.clientY - paperRect.top);
      const centerX = paperRect.left + displayBounds.left + displayBounds.width / 2;
      const centerY = paperRect.top + displayBounds.top + displayBounds.height / 2;
      const startDistance = Math.max(1, Math.hypot(event.clientX - centerX, event.clientY - centerY));
      let deltaX = 0;
      let deltaY = 0;
      let scale = 1;
      let changed = false;
      box.setPointerCapture?.(event.pointerId);
      const onMove = (moveEvent) => {
        if (resizing) {
          const distance = Math.hypot(moveEvent.clientX - centerX, moveEvent.clientY - centerY);
          scale = Math.max(0.1, Math.min(20, distance / startDistance));
          deltaX = 0;
          deltaY = 0;
          changed = Math.abs(scale - 1) >= 0.01;
          positionPdfEditorImageBox(box, image, viewport, { scale });
          const width = Math.abs(image.bounds.x1 - image.bounds.x0) * scale;
          const height = Math.abs(image.bounds.y1 - image.bounds.y0) * scale;
          elements.pdfEditorStatus.textContent = `Новый размер: ${width.toFixed(1)} × ${height.toFixed(1)} pt.`;
        } else {
          const currentRect = editor.paper.getBoundingClientRect();
          const point = viewport.convertToPdfPoint(moveEvent.clientX - currentRect.left, moveEvent.clientY - currentRect.top);
          deltaX = point[0] - start[0];
          deltaY = point[1] - start[1];
          scale = 1;
          changed = Math.abs(deltaX) >= 0.08 || Math.abs(deltaY) >= 0.08;
          positionPdfEditorImageBox(box, image, viewport, { deltaX, deltaY });
          elements.pdfEditorStatus.textContent = `Новое положение: сдвиг ${deltaX.toFixed(1)} × ${deltaY.toFixed(1)} pt.`;
        }
      };
      const onEnd = () => {
        box.removeEventListener('pointermove', onMove);
        box.removeEventListener('pointerup', onEnd);
        box.removeEventListener('pointercancel', onEnd);
        box.releasePointerCapture?.(event.pointerId);
        if (changed) commitPdfEditorTransform(editor, image, { deltaX, deltaY, scale });
        else renderPdfEditorImageBoxes();
      };
      box.addEventListener('pointermove', onMove);
      box.addEventListener('pointerup', onEnd, { once: true });
      box.addEventListener('pointercancel', onEnd, { once: true });
    });
    editor.imageLayer.appendChild(box);
  });
}

async function renderPdfEditorPage() {
  const editor = state.pdfEditor;
  if (!editor?.document) return;
  editor.renderToken = (editor.renderToken || 0) + 1;
  const renderToken = editor.renderToken;
  const pageIndex = editor.pageIndex;
  const page = await editor.document.getPage(pageIndex + 1);
  if (state.pdfEditor !== editor || editor.renderToken !== renderToken) return;
  const baseViewport = page.getViewport({ scale: 1 });
  const availableWidth = Math.max(200, elements.pdfEditorPageHost.clientWidth - 32);
  const scale = Math.min(1.5, availableWidth / baseViewport.width);
  const viewport = page.getViewport({ scale });
  const pixelRatio = Math.min(window.devicePixelRatio || 1, 2);
  const paper = document.createElement('div');
  paper.className = 'pdf-editor-paper';
  paper.style.width = `${viewport.width}px`;
  paper.style.height = `${viewport.height}px`;
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width * pixelRatio);
  canvas.height = Math.ceil(viewport.height * pixelRatio);
  canvas.style.width = `${viewport.width}px`;
  canvas.style.height = `${viewport.height}px`;
  paper.appendChild(canvas);
  const imageLayer = document.createElement('div');
  imageLayer.className = 'pdf-editor-image-layer';
  paper.appendChild(imageLayer);
  elements.pdfEditorPageHost.replaceChildren(paper);
  editor.paper = paper;
  editor.imageLayer = imageLayer;
  editor.viewport = viewport;
  const context = canvas.getContext('2d', { alpha: false });
  try {
    await page.render({
      canvasContext: context,
      viewport,
      transform: [pixelRatio, 0, 0, pixelRatio, 0, 0],
      background: '#ffffff',
    }).promise;
  } catch (error) {
    if (state.pdfEditor === editor && editor.renderToken === renderToken) {
      elements.pdfEditorStatus.textContent = error.message || 'Не удалось отрисовать страницу PDF.';
    }
    return;
  }
  if (state.pdfEditor !== editor || editor.renderToken !== renderToken) return;
  renderPdfEditorImageBoxes();
  updatePdfEditorPageControls();
}

async function selectPdfEditorImage(imageId) {
  const editor = state.pdfEditor;
  if (!editor || editor.busy || editor.saving) return;
  const image = editor.images.find((item) => item.id === imageId);
  if (!image) return;
  editor.selectedImageId = image.id;
  updatePdfEditorControls();
  if (image.pageIndex !== editor.pageIndex) {
    editor.pageIndex = image.pageIndex;
    await renderPdfEditorPage();
  } else {
    renderPdfEditorImageBoxes();
  }
}

async function openPdfEditorSelection() {
  const item = getPdfEditorItem(elements.pdfEditorSelect.value);
  if (!pdfEditorItemAvailable(item) || state.processing) return;
  const requestId = (state.pdfEditorOpenRequestId || 0) + 1;
  state.pdfEditorOpenRequestId = requestId;
  let document = null;
  elements.pdfEditorOpenButton.disabled = true;
  elements.pdfEditorSelectionStatus.textContent = `Открываем «${item.label}»…`;
  try {
    const bytes = await readPdfEditorItemBytes(item);
    if (requestId !== state.pdfEditorOpenRequestId) return;
    document = await pdfjsLib.getDocument({ data: new Uint8Array(bytes) }).promise;
    if (requestId !== state.pdfEditorOpenRequestId) {
      await document.destroy().catch(() => {});
      return;
    }
    const { inspectPdfImages } = await loadPdfImageEditorModule();
    const allImages = await inspectPdfImages(bytes);
    if (requestId !== state.pdfEditorOpenRequestId) {
      await document.destroy().catch(() => {});
      return;
    }
    const addedImageIds = new Set(item.editorImageIds || []);
    const images = filterPdfEditorImages(allImages, item, { includeIds: [...addedImageIds] });
    state.pdfEditor = {
      item,
      bytes: new Uint8Array(bytes),
      document,
      allImages,
      allImageCount: allImages.length,
      images,
      addedImageIds,
      pageIndex: images[0]?.pageIndex || 0,
      selectedImageId: images[0]?.id || '',
      dirty: false,
      busy: false,
      saving: false,
      renderToken: 0,
      viewport: null,
      paper: null,
      imageLayer: null,
    };
    elements.pdfEditorActiveTitle.textContent = item.label;
    elements.pdfEditorChooseView.hidden = true;
    elements.pdfEditorWorkspace.hidden = false;
    renderPdfEditorImageOptions();
    elements.pdfEditorStatus.textContent = images.length
      ? item.kind === 'batch'
        ? `Найдено вставленных изображений: ${images.length}. Можно перемещать, менять размер, удалять их и добавлять PNG/JPG.`
        : `Найдено отдельных изображений: ${images.length}. Можно перемещать, менять размер, удалять их и добавлять PNG/JPG.`
      : item.kind === 'batch' && allImages.length
        ? 'В PDF есть изображения, но они не совпали с пропорциями вставленных подписи/печати. Их можно не затрагивать, а добавить PNG/JPG.'
        : 'Отдельные изображения не найдены. Некоторые PDF хранят картинки как inline-фрагменты или внутри формы; добавление PNG/JPG доступно.';
    await renderPdfEditorPage();
  } catch (error) {
    if (requestId !== state.pdfEditorOpenRequestId) {
      await document?.destroy().catch(() => {});
      return;
    }
    if (state.pdfEditor?.document === document) {
      state.pdfEditor = null;
      elements.pdfEditorWorkspace.hidden = true;
      elements.pdfEditorChooseView.hidden = false;
      elements.pdfEditorPageHost.replaceChildren();
    }
    await document?.destroy().catch(() => {});
    elements.pdfEditorSelectionStatus.textContent = error.message || 'Не удалось открыть PDF.';
    elements.pdfEditorOpenButton.disabled = false;
  }
}

async function clearPdfEditorWorkspace() {
  state.pdfEditorOpenRequestId += 1;
  const editor = state.pdfEditor;
  state.pdfEditor = null;
  elements.pdfEditorWorkspace.hidden = true;
  elements.pdfEditorChooseView.hidden = false;
  elements.pdfEditorPageHost.replaceChildren();
  if (editor?.document) await editor.document.destroy().catch(() => {});
  if (editor?.dirty) showToast('Несохранённые правки PDF закрыты без сохранения.', 'info');
  renderPdfEditorOptions();
}

async function importPdfEditorFiles() {
  if (state.processing || state.copyingFailedFiles) return;
  if (typeof window.showOpenFilePicker === 'function') {
    try {
      const handles = await window.showOpenFilePicker({
        multiple: true,
        types: [{ description: 'PDF', accept: { 'application/pdf': ['.pdf'] } }],
      });
      for (const handle of handles) {
        const file = await handle.getFile();
        state.pdfEditorExternalItems.push({
          id: crypto.randomUUID(),
          kind: 'external',
          label: `С диска · ${file.name}`,
          file,
          fileHandle: handle,
        });
      }
      renderPdfEditorOptions();
      return;
    } catch (error) {
      if (error?.name === 'AbortError') return;
      if (!elements.pdfEditorFileInput) throw error;
    }
  }
  elements.pdfEditorFileInput.click();
}

async function addPdfEditorImage(file) {
  const editor = state.pdfEditor;
  if (!editor || !file) return;
  const extension = String(file.name || '').toLowerCase().split('.').at(-1);
  const mimeType = file.type || (extension === 'png' ? 'image/png' : ['jpg', 'jpeg'].includes(extension) ? 'image/jpeg' : '');
  if (!['image/png', 'image/jpeg', 'image/jpg'].includes(mimeType.toLowerCase())) {
    showToast('Добавить можно только PNG или JPG.', 'error');
    return;
  }
  await runPdfEditorMutation(editor, async () => {
    const { addPdfImage, inspectPdfImages } = await loadPdfImageEditorModule();
    const imageBytes = new Uint8Array(await file.arrayBuffer());
    const bytes = await addPdfImage(editor.bytes, {
      pageIndex: editor.pageIndex,
      imageBytes,
      mimeType,
    });
    const existingIds = new Set(editor.allImages.map((image) => image.id));
    const imagesAfterAdd = await inspectPdfImages(bytes);
    const addedImage = imagesAfterAdd.find((image) => image.pageIndex === editor.pageIndex && !existingIds.has(image.id));
    if (!addedImage) throw new Error('Добавленное изображение не удалось найти в PDF.');
    return {
      bytes,
      addedImageId: addedImage.id,
      selectedImageId: addedImage.id,
      status: `Добавлено «${file.name}». Перетащите рамку или измените размер; сохранение пока не выполнено.`,
    };
  });
}

async function deletePdfEditorSelectedImage() {
  const editor = state.pdfEditor;
  const image = editor?.images.find((item) => item.id === editor.selectedImageId);
  if (!editor || !image) return;
  await runPdfEditorMutation(editor, async () => {
    const { deletePdfImages } = await loadPdfImageEditorModule();
    return {
      bytes: await deletePdfImages(editor.bytes, [image]),
      selectedImageId: '',
      status: 'Выбранное изображение удалено из предпросмотра. Сохраните правки или продолжите редактирование.',
    };
  });
}

async function savePdfEditorChanges() {
  const editor = state.pdfEditor;
  if (!editor?.dirty || editor.saving || editor.busy) return;
  editor.saving = true;
  updatePdfEditorControls();
  try {
    const choice = await requestPdfEditorSaveChoice(editor.item);
    if (!choice) return;
    const message = choice === 'replace'
      ? await replacePdfEditorItem(editor.item, editor.bytes)
      : await savePdfEditorCopy(editor.item, editor.bytes);
    editor.dirty = false;
    elements.pdfEditorStatus.textContent = 'Правки сохранены. Можно продолжить редактировать изображения.';
    showToast(message);
  } catch (error) {
    showToast(error.message || 'Не удалось сохранить изменения PDF.', 'error');
  } finally {
    if (state.pdfEditor === editor) {
      editor.saving = false;
      updatePdfEditorControls();
    }
  }
}

function dateStamp() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function generateArchiveWithProgress(zip, onProgress) {
  const { stream, promise } = createArchiveStream(zip, onProgress);
  state.archiveStream = stream;
  return promise.finally(() => {
    if (state.archiveStream === stream) state.archiveStream = null;
  });
}

async function processBatch() {
  if (state.processing || state.copyingFailedFiles || state.conditionValuesScanRunning) return;
  const conditionalPlacements = state.placements.filter(isConditionalPlacement);
  const hasBrokenPlacementAssets = state.placements.some((placement) => (
    !getAsset(placement.assetId)
    || (isConditionalPlacement(placement) && !areConditionalRulesValid(placement))
  ));
  const needsConditionCell = conditionalPlacements.some((placement) => !placement.conditionCellAnchor);
  const hasValidPlacement = Boolean(state.placements.length > 0 && state.assets.length > 0 && state.sampleFile && state.wordAnalysis
    && !hasBrokenPlacementAssets && !needsConditionCell
    && state.placements.every((placement) => placement.cellAnchor || placement.pageIndex < state.wordAnalysis.pageCount));
  const plan = buildProcessingPlan({
    wordFiles: state.wordFiles,
    powerPointFiles: state.powerPointFiles,
    hasPlacements: state.placements.length > 0,
    hasValidPlacement,
    keepDocxCopy: elements.keepDocxOption.checked,
    wordPdfSelected: elements.wordPdfOption.checked,
    wordPdfAvailable: hasWordPdfEngine(),
    powerPointPdfSelected: elements.powerPointPdfOption.checked,
    powerPointPdfAvailable: canCreatePresentationPdf(),
  });
  if (!plan.conversionOnly && state.wordFiles.length && hasBrokenPlacementAssets) {
    showToast('Проверьте настройки каждой позиции: добавьте пары «фамилия → файл» и выберите файл по умолчанию.', 'error');
    return;
  }
  if (!plan.conversionOnly && state.wordFiles.length && needsConditionCell) {
    showToast('Укажите источник фамилии для каждой условной позиции: справа от ячейки вставки он подставляется автоматически, если такая ячейка есть.', 'error');
    return;
  }
  if (!plan.conversionOnly && state.wordFiles.length && (!state.wordAnalysis
    || state.placements.some((placement) => !placement.cellAnchor && placement.pageIndex >= state.wordAnalysis.pageCount))) {
    showToast('Выберите страницу с сохранённой точкой привязки в Word или укажите целевую ячейку таблицы.', 'error');
    return;
  }
  if (!plan.canProcess) {
    showToast(plan.conversionOnly
      ? 'Без изображений выберите хотя бы один доступный PDF-экспорт для документов или презентаций.'
      : state.wordFiles.length && !elements.keepDocxOption.checked
        ? 'Чтобы получить результат, включите копию Word или выберите доступный PDF-экспорт.'
        : 'Выберите Word/Writer-документ для размещения подписей или включите PDF для презентаций.', 'error');
    return;
  }

  const keepDocxCopy = plan.keepDocxCopy;
  const fallbackOnMissingCell = elements.cellFallbackOption.checked;
  const doWordPdf = plan.doWordPdf;
  const doPowerPointPdf = plan.doPowerPointPdf;
  const directSave = elements.directSaveOption.checked;
  let outputDirectory = null;
  if (directSave) {
    if (!hasSelectedOutputDirectory()) {
      showToast('Сначала нажмите «Выбрать диск и папку…» и укажите место сохранения.', 'error');
      updateProcessButton();
      return;
    }
    outputDirectory = {
      handle: state.outputDirectoryHandle,
      directoryId: state.outputDirectoryId,
      path: state.outputDirectoryPath,
      name: state.outputDirectoryName || state.outputDirectoryHandle?.name || '',
    };
  }

  const wordFiles = [...state.wordFiles];
  const wordFilesToProcess = plan.wordFilesToProcess;
  const powerPointFiles = [...state.powerPointFiles];
  const powerPointFilesToProcess = plan.powerPointFilesToProcess;
  const placements = state.placements.map((placement) => ({ ...placement }));
  const assets = [...state.assets];
  const zip = directSave ? null : new JSZip();
  const usedOutputPaths = new Set();
  const report = [];
  const cellPlacementsExist = placements.some((placement) => placement.cellAnchor);
  const pagePlacementsExist = placements.some((placement) => !placement.cellAnchor);
  const basePlacementMode = cellPlacementsExist
    ? (pagePlacementsExist ? 'Ячейка и координаты страницы' : 'Ячейка таблицы')
    : 'Координаты страницы';
  const initialPlacementMode = placements.some(isConditionalPlacement)
    ? `${basePlacementMode}; выбор файла по ФИО`
    : basePlacementMode;
  const mayForceFallbackPdf = fallbackOnMissingCell
    && cellPlacementsExist
    && hasWordPdfEngine()
    && (isLocalAppOrigin() || elements.wordPdfOption.checked);
  const mayQueueWordPdf = doWordPdf || mayForceFallbackPdf;
  const logRows = [];
  const logRowByFile = new Map();
  for (const file of wordFiles) {
    const logRow = {
      sourcePath: outputPathFor(file),
      insertionResult: plan.conversionOnly ? '—' : 'Не обработан',
      docxCopyResult: plan.conversionOnly
        ? '—'
        : keepDocxCopy ? 'Ожидает создания' : 'Не сохраняется (режим PDF)',
      pdfResult: doWordPdf
        ? 'Ожидает конвертации'
        : mayForceFallbackPdf ? 'PDF при резервном размещении' : 'Не запрашивался',
      placementMode: plan.conversionOnly ? '—' : initialPlacementMode,
      docxOutputPath: '',
      pdfOutputPath: '',
      notes: '',
    };
    logRows.push(logRow);
    logRowByFile.set(file, logRow);
  }
  for (const file of powerPointFiles) {
    const logRow = {
      sourcePath: outputPathFor(file),
      insertionResult: '—',
      docxCopyResult: '—',
      pdfResult: doPowerPointPdf ? 'Ожидает конвертации' : 'Не запрашивался',
      placementMode: '—',
      docxOutputPath: '',
      pdfOutputPath: '',
      notes: '',
    };
    logRows.push(logRow);
    logRowByFile.set(file, logRow);
  }
  const appendLogNote = (row, text) => {
    if (!row || !text) return;
    row.notes = row.notes ? `${row.notes} | ${text}` : text;
  };
  let outputCount = 0;
  let logWritten = false;
  const tasks = wordFilesToProcess.length + powerPointFilesToProcess.length;
  let completed = 0;
  const pendingWordPdfs = [];
  const pendingPowerPointPdfs = [];
  const pendingSize = (jobs) => jobs.reduce((total, job) => total + job.bytes.byteLength, 0);
  const shouldFlush = (jobs) => jobs.length >= MAX_PDF_BATCH_FILES || pendingSize(jobs) >= MAX_PDF_BATCH_BYTES;
  const shouldFlushBefore = (jobs, nextBytes) => jobs.length >= MAX_PDF_BATCH_FILES || pendingSize(jobs) + nextBytes > MAX_PDF_BATCH_BYTES;
  const reservePath = async (requestedPath, label = 'копия') => directSave
    ? reserveOutputFilePath(outputDirectory, usedOutputPaths, requestedPath, label)
    : uniqueArchivePath(zip, requestedPath, label);
  const reservePowerPointPdfPath = async (requestedPath) => directSave
    ? reserveOutputFilePath(outputDirectory, usedOutputPaths, requestedPath, 'PowerPoint')
    : reservePresentationPdfOutputPath(requestedPath, (candidate) => Boolean(zip.file(candidate)));
  const saveOutput = async (name, bytes) => {
    if (directSave) await writeOutputFileToSelectedDirectory(outputDirectory, name, bytes);
    else zip.file(name, bytes);
    outputCount += 1;
  };
  const finishTask = () => {
    completed += 1;
    updateProgress(completed, tasks, `Обработано ${completed} из ${tasks}`);
    elements.resultsSummary.textContent = `${completed} из ${tasks}`;
  };
  const pdfJobName = (job) => job.kind === 'word' ? job.displayName : job.sourcePath;
  const recordPdfFailure = (job, message) => {
    const docxReady = job.kind === 'word' && job.logRow?.docxCopyResult === 'Сохранена';
    const status = docxReady ? 'warning' : 'error';
    const text = job.kind === 'word'
      ? `${docxReady ? 'DOCX сохранён; ' : ''}PDF не создан: ${message}`
      : message;
    if (job.logRow) {
      job.logRow.pdfResult = `Ошибка: ${message}`;
      appendLogNote(job.logRow, text);
    }
    report.push({ name: pdfJobName(job), status, message: text });
    addResultLine(pdfJobName(job), status, text);
    finishTask();
  };
  const recordPdfSuccess = async (job, bytes) => {
    try {
      const path = job.kind === 'word'
        ? await reservePath(job.requestedPath, 'Word PDF')
        : await reservePowerPointPdfPath(job.requestedPath);
      await saveOutput(path, bytes);
      if (job.logRow) {
        job.logRow.pdfResult = 'Создан';
        job.logRow.pdfOutputPath = path;
      }
      report.push({
        name: path,
        status: 'success',
        message: job.kind === 'word' ? 'PDF создан' : 'PDF создан, презентация не изменена',
      });
      addResultLine(path, 'success', job.kind === 'word' ? 'PDF' : 'PDF · исходный файл не изменён');
      if (job.kind === 'word' && job.editorEligible) {
        state.pdfEditorItems.push({
          id: crypto.randomUUID(),
          kind: 'batch',
          label: `${path} · ${job.editorReason}`,
          path,
          storage: directSave ? 'directory' : 'archive',
          directoryHandle: directSave ? outputDirectory.handle : null,
          directoryId: directSave ? outputDirectory.directoryId : '',
          editorAssets: job.editorAssets || [],
        });
        renderPdfEditorOptions();
      }
    } catch (error) {
      recordPdfFailure(job, error.message || 'Не удалось сохранить PDF.');
      return;
    }
    finishTask();
  };
  const markPdfJobsStopped = (jobs) => {
    for (const job of jobs) recordPdfFailure(job, 'Остановлено пользователем до сохранения PDF.');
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
          const bytes = await convertFileToPdfBytes(batch[0].bytes, batch[0].file.name, state.pdfEngine);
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
          const engineName = pdfEngineLabel(state.pdfEngine, job.kind === 'powerpoint' ? 'powerpoint' : 'word');
          recordPdfFailure(job, error.message || `Не удалось связаться с ${engineName}.`);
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
          const engineName = pdfEngineLabel(state.pdfEngine, result.job.kind === 'powerpoint' ? 'powerpoint' : 'word');
          recordPdfFailure(result.job, result.error || `Выбранный движок ${engineName} не создал PDF.`);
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
  const writeProcessingLog = async () => {
    if (logWritten) return;
    for (const row of logRows) {
      if (row.insertionResult === 'Не обработан') {
        row.insertionResult = state.stopRequested ? 'Не выполнена (остановлено)' : 'Не выполнена';
        if (row.docxCopyResult === 'Ожидает создания') row.docxCopyResult = 'Не создана';
        if (row.pdfResult === 'Ожидает конвертации' || row.pdfResult === 'PDF при резервном размещении') {
          row.pdfResult = state.stopRequested ? 'Не выполнена (остановлено)' : 'Не выполнялась';
        }
      } else if (row.insertionResult === '—' && row.pdfResult === 'Ожидает конвертации') {
        row.pdfResult = state.stopRequested ? 'Не выполнена (остановлено)' : 'Не выполнялась';
      }
    }
    const now = new Date();
    const time = [now.getHours(), now.getMinutes(), now.getSeconds()].map((part) => String(part).padStart(2, '0')).join('-');
    const requestedName = `Журнал-обработки-${dateStamp()}-${time}.csv`;
    const path = await reservePath(requestedName, 'журнал');
    await saveOutput(path, new TextEncoder().encode(buildProcessingLogCsv(logRows)));
    logWritten = true;
    report.push({ name: path, status: 'success', message: 'Табличный журнал CSV создан' });
    addResultLine(path, 'success', 'табличный журнал CSV');
  };

  state.lastZipBlob = null;
  state.lastZipName = '';
  state.lastResult = null;
  state.failedFileCopies = [];
  state.pdfEditorItems = [];
  renderPdfEditorOptions();
  updateFailedFileCopyActions();
  elements.resultList.replaceChildren();
  elements.resultsTitle.textContent = 'Обработка документов';
  elements.resultsSummary.textContent = `0 из ${tasks}`;
  elements.downloadAgainButton.hidden = true;
  elements.resultsPanel.hidden = false;
  setProcessing(true);
  updateProgress(0, tasks, 'Подготовка файлов…');

  try {
    if (plan.conversionOnly) {
      for (const file of wordFilesToProcess) {
        if (!await waitForProcessingResume()) break;
        const logRow = logRowByFile.get(file);
        try {
          updateProgress(completed, tasks, `Подготавливаем PDF без вставки изображений: ${outputPathFor(file)}`);
          const pdfSourceFile = extensionOf(file) === 'doc'
            ? await getEditableWordFile(file, { useCache: false })
            : file;
          const bytes = new Uint8Array(await pdfSourceFile.arrayBuffer());
          logRow.pdfResult = 'Ожидает конвертации';
          pendingWordPdfs.push({
            kind: 'word',
            file: pdfSourceFile,
            displayName: outputPathFor(file),
            requestedPath: siblingPdfPath(file),
            bytes,
            logRow,
            editorEligible: false,
          });
          if (pendingWordPdfs.length && shouldFlush(pendingWordPdfs)) {
            const continuing = await flushPdfJobs(pendingWordPdfs.splice(0));
            if (!continuing) break;
          }
        } catch (error) {
          logRow.pdfResult = `Ошибка подготовки: ${error.message || 'ошибка чтения документа.'}`;
          appendLogNote(logRow, `PDF не создан: ${error.message || 'не удалось подготовить документ.'}`);
          const message = `PDF не создан: ${error.message || 'не удалось подготовить документ.'}`;
          report.push({ name: outputPathFor(file), status: 'error', message });
          addResultLine(outputPathFor(file), 'error', message);
          finishTask();
        }
        if (state.stopRequested) break;
      }
      if (pendingWordPdfs.length) {
        if (state.stopRequested) markPendingWordPdfsStopped();
        else await flushPdfJobs(pendingWordPdfs.splice(0));
      }
    } else if (wordFilesToProcess.length) {
      for (const file of wordFilesToProcess) {
        if (!await waitForProcessingResume()) break;
        if (mayQueueWordPdf && pendingWordPdfs.length && shouldFlushBefore(pendingWordPdfs, file.size || 0)) {
          const continuing = await flushPdfJobs(pendingWordPdfs.splice(0));
          if (!continuing) break;
        }
        const requestedPath = outputPathFor(file);
        const docxOutputPath = wordCopyPathFor(file);
        const displayName = keepDocxCopy ? await reservePath(docxOutputPath, 'DOCX') : docxOutputPath;
        const logRow = logRowByFile.get(file);
        let modified = null;
        let insertionSucceeded = false;
        let fallbackUsed = false;
        let fallbackAttempted = false;
        let conditionResultRecorded = false;
        let conditionResultSummary = null;
        let conditionSelections = [];
        const onConditionResult = ({ selections }) => {
          if (conditionResultRecorded || !conditionalPlacements.length) return;
          conditionResultRecorded = true;
          conditionSelections = selections.map((selection) => ({
            placementId: selection.placement.id,
            assetId: selection.assetId,
            usedFallback: selection.usedFallback,
            issue: selection.issue || '',
          }));
          conditionResultSummary = summarizeConditionalFallback({ selections, placements, assets });
        };
        try {
          updateProgress(completed, tasks, `Добавляем изображения: ${requestedPath}`);
          const editableFile = await getEditableWordFile(file, { useCache: file === state.sampleFile });
          const input = await editableFile.arrayBuffer();
          try {
            modified = await addImagesToDocx(input, placements, assets, {
              onConditionResult,
            });
          } catch (error) {
            if (!fallbackOnMissingCell || error.code !== 'DOCX_CELL_NOT_FOUND') throw error;
            fallbackAttempted = true;
            const pagePlacements = pageCoordinateFallbackPlacements(placements);
            try {
              modified = await addImagesToDocx(input, pagePlacements, assets, {
                onConditionResult,
              });
              fallbackUsed = true;
            } catch (fallbackError) {
              appendLogNote(logRow, `Ячейка не найдена; резервная вставка по странице не удалась: ${fallbackError.message || 'ошибка.'}`);
              throw fallbackError;
            }
          }
          insertionSucceeded = true;
          logRow.insertionResult = fallbackUsed ? 'Вставлено с резервом' : 'Вставлено';
          logRow.placementMode = fallbackUsed ? 'Координаты страницы (ячейка не найдена)' : initialPlacementMode;
          if (conditionResultSummary) {
            appendLogNote(logRow, conditionResultSummary.note);
            report.push({ name: requestedPath, status: 'warning', message: conditionResultSummary.message });
            addResultLine(requestedPath, 'warning', conditionResultSummary.message);
          }
          if (fallbackUsed) {
            const message = 'Ячейка не найдена; все изображения размещены по координатам страницы';
            appendLogNote(logRow, message);
            report.push({ name: requestedPath, status: 'warning', message });
            addResultLine(requestedPath, 'warning', message);
          }

          if (keepDocxCopy) {
            try {
              await saveOutput(displayName, modified);
              logRow.docxCopyResult = 'Сохранена';
              logRow.docxOutputPath = displayName;
              report.push({ name: displayName, status: 'success', message: 'DOCX создан' });
              addResultLine(displayName, 'success', 'DOCX');
            } catch (error) {
              logRow.docxCopyResult = 'Ошибка сохранения';
              appendLogNote(logRow, `Не удалось сохранить DOCX: ${error.message || 'ошибка записи.'}`);
              report.push({ name: displayName, status: 'error', message: error.message || 'Не удалось сохранить DOCX.' });
              addResultLine(displayName, 'error', error.message || 'Не удалось сохранить DOCX.');
            }
          } else {
            logRow.docxCopyResult = 'Не сохранялась (режим PDF)';
          }

          const shouldCreatePdf = doWordPdf || (fallbackUsed && mayForceFallbackPdf);
          if (shouldCreatePdf) {
            const editorMetadata = getPdfEditorMetadata({ placements, conditionSelections, assets, fallbackUsed });
            logRow.pdfResult = 'Ожидает конвертации';
            pendingWordPdfs.push({
              kind: 'word',
              file: editableFile,
              displayName,
              requestedPath: siblingPdfPath(file),
              bytes: modified,
              logRow,
              editorEligible: editorMetadata.eligible,
              editorReason: editorMetadata.reason,
              editorAssets: editorMetadata.assets,
            });
          } else if (fallbackUsed) {
            const wordPdfAvailable = hasWordPdfEngine();
            const message = !wordPdfAvailable
              ? `Резервная вставка выполнена, но PDF не создан: ${pdfEngineLabel()} недоступен.`
              : 'Резервная вставка выполнена; для PDF в удалённом превью включите «PDF для документов Word».';
            logRow.pdfResult = wordPdfAvailable ? 'Не запрошивался (удалённый экспорт выключен)' : 'Недоступно';
            appendLogNote(logRow, message);
            report.push({ name: requestedPath, status: 'warning', message });
            addResultLine(requestedPath, 'warning', message);
            finishTask();
          } else {
            logRow.pdfResult = 'Не запрашивался';
            finishTask();
          }
        } catch (error) {
          if (!insertionSucceeded) {
            logRow.insertionResult = 'Ошибка';
            logRow.placementMode = fallbackAttempted ? 'Резерв по координатам страницы — ошибка' : initialPlacementMode;
            logRow.docxCopyResult = keepDocxCopy ? 'Не создана' : 'Не сохранялась (ошибка вставки)';
            logRow.pdfResult = 'Не выполнялась';
          }
          appendLogNote(logRow, error.message || 'Не удалось обработать DOCX.');
          report.push({ name: displayName, status: 'error', message: error.message || 'Не удалось обработать DOCX' });
          addResultLine(displayName, 'error', error.message || 'Не удалось обработать DOCX');
          finishTask();
        } finally {
          modified = null;
        }
        if (pendingWordPdfs.length && shouldFlush(pendingWordPdfs)) {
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

    if (powerPointFilesToProcess.length && !state.stopRequested) {
      for (const file of powerPointFilesToProcess) {
        if (!await waitForProcessingResume()) break;
        const logRow = logRowByFile.get(file);
        if (pendingPowerPointPdfs.length && shouldFlushBefore(pendingPowerPointPdfs, file.size || 0)) {
          const continuing = await flushPdfJobs(pendingPowerPointPdfs.splice(0));
          if (!continuing) break;
        }
        try {
          updateProgress(completed, tasks, `Подготавливаем PDF: ${outputPathFor(file)}`);
          const bytes = new Uint8Array(await file.arrayBuffer());
          pendingPowerPointPdfs.push({
            kind: 'powerpoint',
            file,
            sourcePath: outputPathFor(file),
            requestedPath: powerPointPdfPath(file),
            bytes,
            logRow,
          });
          logRow.pdfResult = 'Ожидает конвертации';
        } catch (error) {
          logRow.pdfResult = 'Ошибка чтения';
          appendLogNote(logRow, error.message || 'Не удалось прочитать презентацию.');
          report.push({ name: outputPathFor(file), status: 'error', message: error.message || 'Не удалось прочитать презентацию.' });
          addResultLine(outputPathFor(file), 'error', error.message || 'Не удалось прочитать презентацию.');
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

    await writeProcessingLog();
    let stopped = state.stopRequested;
    if (outputCount === 0) {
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
      state.lastResult = { report, outputCount, directSave, outputFolderName: outputDirectory?.name || null, stopped };
      elements.resultsTitle.textContent = stopped
        ? 'Остановлено — частичный результат сохранён'
        : errors || warnings ? 'Файлы сохранены с замечаниями' : 'Готово — файлы сохранены';
      elements.resultsSummary.textContent = `${outputCount} файлов, включая CSV-журнал · папка «${outputDirectory.name}»${stopped ? ' · остановлено' : errors || warnings ? ` · ошибок ${errors}, замечаний ${warnings}` : ''}`;
      elements.downloadAgainButton.hidden = true;
      updateProgress(completed, tasks, stopped
        ? `Остановлено. Уже сохранённые файлы находятся в «${outputDirectory.name}»`
        : `Результаты сохранены в «${outputDirectory.name}»`);
      elements.runHint.textContent = stopped
        ? `Обработка остановлена. Уже сохранено файлов: ${outputCount}; проверьте список и папку «${outputDirectory.name}».`
        : errors || warnings
          ? `Сохранено файлов: ${outputCount}; ошибок: ${errors}, замечаний: ${warnings}. Проверьте список.`
          : `Готово. Файлы сохранены в «${outputDirectory.name}»; оригиналы не изменялись.`;
      return;
    }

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
    const archiveAction = desktopApp ? 'сохранён в системную папку «Загрузки»' : 'скачан браузером';
    elements.resultsTitle.textContent = stopped
      ? `Остановлено — частичный архив ${archiveAction}`
      : errors || warnings ? 'Архив собран с замечаниями' : `Готово — архив ${archiveAction}`;
    elements.resultsSummary.textContent = `${outputCount} файлов, включая CSV-журнал · ${formatBytes(archive.size)}${stopped ? ' · остановлено' : ''}`;
    elements.downloadAgainButton.hidden = false;
    updateProgress(completed, tasks, stopped
      ? `Частичный архив ${archiveName} ${archiveAction}`
      : `Архив ${archiveName} ${archiveAction}`);
    elements.runHint.textContent = stopped
      ? desktopApp
        ? 'Обработка остановлена; частичный архив сохранён в системную папку «Загрузки».'
        : 'Обработка остановлена; скачан браузером архив с уже подготовленными файлами.'
      : errors || warnings ? `Архив создан; ошибок: ${errors}, замечаний: ${warnings}. Проверьте отчёт и CSV-журнал.` : 'Архив готов. Оригиналы в выбранной папке не изменялись.';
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
    state.failedFileCopies = collectFailedSourceFiles(wordFilesToProcess, powerPointFilesToProcess, logRowByFile, {
      wordPdfRequested: doWordPdf,
      fallbackPdfRequested: mayForceFallbackPdf,
      presentationPdfRequested: doPowerPointPdf,
      insertionRequired: !plan.conversionOnly,
    }).map((file) => ({ file, path: outputPathFor(file) }));
    setProcessing(false);
    renderPdfEditorOptions();
    elements.progressWrap.hidden = false;
  }
}

async function activateTableCellSelectionMode(mode) {
  if (state.processing || state.copyingFailedFiles) return false;
  if (!isCurrentPreviewPageReady()) {
    showToast('Дождитесь готовности текущего предпросмотра страницы.', 'info');
    return false;
  }
  const targetSelection = mode === 'target';
  if (!targetSelection && !isConditionalPlacement(getSelectedPlacement())) {
    showToast('Выберите условное размещение перед выбором ячейки ФИО.', 'error');
    return false;
  }
  const active = targetSelection ? state.cellSelectionMode : state.conditionCellSelectionMode;
  if (active) {
    state.reopenPlacementRulesAfterConditionCell = false;
    state.collectPlacementValuesAfterConditionCell = false;
    state.cellSelectionMode = false;
    state.conditionCellSelectionMode = false;
    refreshPdfCellSelectionOverlay();
    refreshCellAnchorClasses();
    updateTableAnchorControls();
    return false;
  }
  if (!state.sampleFile || !state.wordAnalysis?.tables?.length) return false;
  if (state.tableTargetMappingError && state.previewMode !== 'pdf') {
    showToast(state.tableTargetMappingError, 'error');
    updateTableAnchorControls();
    return false;
  }

  const renderToken = state.renderToken;
  const requestId = ++state.cellSelectionRequestId;
  if (state.previewMode === 'pdf') {
    state.cellSelectionPreparing = true;
    updatePreviewControls();
    updateTableAnchorControls();
    try {
      const guide = await ensurePdfCellGuideReady();
      if (renderToken !== state.renderToken || requestId !== state.cellSelectionRequestId) return false;
      if (!guide) throw new Error(PDF_CELL_OVERLAY_UNAVAILABLE);
      const pageMap = await ensurePdfCellGuidePageMap(state.pageIndex, guide);
      if (!pageMap?.rectangles.length) {
        throw new Error('На этой странице PDF выбранного движка не найдены видимые ячейки таблицы.');
      }
    } catch (error) {
      if (renderToken === state.renderToken && requestId === state.cellSelectionRequestId) {
        showToast(error?.message || PDF_CELL_OVERLAY_UNAVAILABLE, 'error');
      }
      return false;
    } finally {
      if (requestId === state.cellSelectionRequestId) {
        state.cellSelectionPreparing = false;
        updatePreviewControls();
        updateTableAnchorControls();
      }
    }
    if (renderToken !== state.renderToken || requestId !== state.cellSelectionRequestId) return false;
  }

  state.cellSelectionMode = targetSelection;
  state.conditionCellSelectionMode = !targetSelection;
  if (state.previewMode === 'pdf' && !refreshPdfCellSelectionOverlay()) {
    state.cellSelectionMode = false;
    state.conditionCellSelectionMode = false;
    refreshPdfCellSelectionOverlay();
    showToast(PDF_CELL_OVERLAY_UNAVAILABLE, 'error');
    return false;
  }
  if (state.previewMode === 'docx'
    && !state.docxPages[state.pageIndex]?.querySelector('.cell-anchor-target[data-cell-anchor-key]')) {
    state.cellSelectionMode = false;
    state.conditionCellSelectionMode = false;
    refreshCellAnchorClasses();
    showToast('На этой странице нет сопоставленных ячеек таблицы DOCX.', 'error');
    return false;
  }
  refreshCellAnchorClasses();
  updateTableAnchorControls();
  return true;
}

async function toggleCellSelectionMode() {
  return activateTableCellSelectionMode('target');
}

async function toggleConditionCellSelectionMode() {
  return activateTableCellSelectionMode('condition');
}

function attachEvents() {
  const openFolderPicker = () => elements.folderInput.click();
  elements.chooseFolderButton.addEventListener('click', openFolderPicker);
  elements.changeFolderButton.addEventListener('click', openFolderPicker);
  elements.emptyChooseFolderButton.addEventListener('click', openFolderPicker);
  elements.folderInput.addEventListener('change', () => {
    const files = Array.from(elements.folderInput.files || []);
    if (!files.length) return;
    let sourceFolderPath = '';
    try {
      sourceFolderPath = window.docxSignDesktop?.getSelectedSourceFolderPath?.() || '';
    } catch {
      sourceFolderPath = '';
    }
    processSourceFolder(files, sourceFolderPath);
    elements.folderInput.value = '';
  });
  elements.unblockOfficeFilesButton.addEventListener('click', () => { void checkAndUnblockOfficeFiles(); });

  elements.addImagesButton.addEventListener('click', () => elements.imageInput.click());
  elements.imageInput.addEventListener('change', async () => {
    const files = Array.from(elements.imageInput.files || []);
    if (files.length) await addImages(files);
    elements.imageInput.value = '';
  });

  elements.sampleSelect.addEventListener('change', () => {
    const index = Number(elements.sampleSelect.value);
    const file = state.wordFiles[index];
    if (!file || file === state.sampleFile) return;
    invalidateResults();
    setSampleFile(file);
  });

  elements.placeImageButton.addEventListener('click', () => {
    if (state.activeAssetId) addPlacement(state.activeAssetId);
  });
  elements.tableAnchorButton.addEventListener('click', () => { void toggleCellSelectionMode(); });
  elements.clearTableAnchorButton.addEventListener('click', clearTableAnchor);
  elements.placementSelect.addEventListener('change', () => selectPlacement(elements.placementSelect.value));
  elements.placementPreviewAsset.addEventListener('change', () => {
    const placement = getSelectedPlacement();
    const assetId = elements.placementPreviewAsset.value;
    if (!placement || !isConditionalPlacement(placement)
      || !getConditionalPreviewAssetOptions(placement).has(assetId)) return;
    state.previewAssetByPlacement.set(placement.id, assetId);
    getPlacementGeometryForAsset(placement, assetId, { create: assetId !== placement.assetId });
    renderPlacementOverlays();
    updatePlacementTools();
  });
  elements.placementModeSelect.addEventListener('change', () => {
    const placement = getSelectedPlacement();
    if (!placement) return;
    placement.mode = elements.placementModeSelect.value;
    if (placement.mode === 'condition') {
      const condition = ensurePlacementCondition(placement);
      if (condition.rules.length === 0 && state.assets.length) {
        const defaultAsset = state.assets.find((asset) => asset.id !== placement.assetId) || state.assets[0];
        condition.rules.push({ matchText: '', assetId: defaultAsset.id });
      }
    }
    invalidateResults();
    updatePlacementTools();
    if (placement.mode === 'condition') openPlacementRulesDialog();
  });
  elements.placementConditionSettingsButton.addEventListener('click', openPlacementRulesDialog);
  elements.choosePlacementValuesCellButton.addEventListener('click', () => { void choosePlacementValuesCellFromDialog(false); });
  elements.placementFallbackAsset.addEventListener('change', () => {
    const placement = getSelectedPlacement();
    if (!placement || !isConditionalPlacement(placement)) return;
    placement.assetId = elements.placementFallbackAsset.value;
    state.previewAssetByPlacement.set(placement.id, placement.assetId);
    invalidateResults();
    renderPlacementOverlays();
  });
  elements.addPlacementRuleButton.addEventListener('click', addPlacementRule);
  elements.collectPlacementValuesButton.addEventListener('click', () => { void collectUniquePlacementValues(); });
  elements.closePlacementRulesDialog.addEventListener('click', () => elements.placementRulesDialog.close());
  elements.donePlacementRulesButton.addEventListener('click', () => elements.placementRulesDialog.close());
  elements.placementRulesDialog.addEventListener('cancel', (event) => {
    if (state.conditionValuesScanRunning) event.preventDefault();
  });
  elements.conditionCellButton.addEventListener('click', () => { void toggleConditionCellSelectionMode(); });
  elements.clearConditionCellButton.addEventListener('click', clearConditionCellAnchor);
  elements.previousPageButton.addEventListener('click', () => changePage(state.pageIndex - 1));
  elements.nextPageButton.addEventListener('click', () => changePage(state.pageIndex + 1));
  elements.zoomOutButton.addEventListener('click', () => changeZoom(-0.1));
  elements.zoomInButton.addEventListener('click', () => changeZoom(0.1));
  elements.placementWidth.addEventListener('input', () => {
    const placement = getSelectedPlacement();
    if (!placement || placement.pageIndex !== state.pageIndex) return;
    const page = pageElementForCurrentPage();
    const assetId = getPlacementPreviewAssetId(placement);
    const asset = getAsset(assetId);
    if (!page || !asset) return;
    const geometry = getPlacementGeometryForAsset(placement, assetId, {
      create: isConditionalPlacement(placement) && assetId !== placement.assetId,
    });
    invalidateResults();
    geometry.width = Number(elements.placementWidth.value) / 100;
    const pageRect = getPageDimensions(page);
    const element = page.querySelector(`[data-placement-id="${CSS.escape(placement.id)}"]`);
    const preview = getPlacementPreviewGeometry(placement, geometry);
    if (element && preview.geometry) {
      const bounded = updatePlacementElement(element, preview.geometry, pageRect, asset);
      geometry.width = bounded.width;
      applyPreviewPositionToSourceGeometry(placement, geometry, preview, bounded);
    }
    elements.placementWidthLabel.textContent = `${Math.round(geometry.width * 100)}%`;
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
  elements.copyFailedFilesButton.addEventListener('click', () => { void copyFailedFilesToDirectory(); });
  elements.pdfEditorButton.addEventListener('click', () => {
    renderPdfEditorOptions();
    elements.pdfEditorChooseView.hidden = false;
    elements.pdfEditorWorkspace.hidden = true;
    elements.pdfEditorDialog.showModal();
  });
  elements.pdfEditorCloseButton.addEventListener('click', () => elements.pdfEditorDialog.close());
  elements.pdfEditorSelect.addEventListener('change', () => {
    elements.pdfEditorOpenButton.disabled = state.processing || !pdfEditorItemAvailable(getPdfEditorItem(elements.pdfEditorSelect.value));
  });
  elements.pdfEditorImportButton.addEventListener('click', () => { void importPdfEditorFiles().catch((error) => showToast(error.message || 'Не удалось открыть окно выбора PDF.', 'error')); });
  elements.pdfEditorFileInput.addEventListener('change', () => {
    const files = Array.from(elements.pdfEditorFileInput.files || []);
    for (const file of files) {
      state.pdfEditorExternalItems.push({
        id: crypto.randomUUID(),
        kind: 'external',
        label: `С диска · ${file.name}`,
        file,
        fileHandle: null,
      });
    }
    elements.pdfEditorFileInput.value = '';
    renderPdfEditorOptions();
  });
  elements.pdfEditorOpenButton.addEventListener('click', () => { void openPdfEditorSelection(); });
  elements.pdfEditorReturnButton.addEventListener('click', () => { void clearPdfEditorWorkspace(); });
  elements.pdfEditorImageSelect.addEventListener('change', () => { void selectPdfEditorImage(elements.pdfEditorImageSelect.value); });
  elements.pdfEditorAddImageButton.addEventListener('click', () => elements.pdfEditorImageFileInput.click());
  elements.pdfEditorImageFileInput.addEventListener('change', () => {
    const [file] = Array.from(elements.pdfEditorImageFileInput.files || []);
    elements.pdfEditorImageFileInput.value = '';
    if (file) void addPdfEditorImage(file);
  });
  elements.pdfEditorDeleteImageButton.addEventListener('click', () => { void deletePdfEditorSelectedImage(); });
  elements.pdfEditorScaleInput.addEventListener('input', previewPdfEditorScale);
  elements.pdfEditorScaleInput.addEventListener('change', commitPdfEditorScale);
  elements.pdfEditorPreviousPageButton.addEventListener('click', () => {
    if (!state.pdfEditor || state.pdfEditor.busy || state.pdfEditor.pageIndex <= 0) return;
    state.pdfEditor.pageIndex -= 1;
    void renderPdfEditorPage();
  });
  elements.pdfEditorNextPageButton.addEventListener('click', () => {
    if (!state.pdfEditor || state.pdfEditor.busy || state.pdfEditor.pageIndex >= state.pdfEditor.document.numPages - 1) return;
    state.pdfEditor.pageIndex += 1;
    void renderPdfEditorPage();
  });
  elements.pdfEditorSaveButton.addEventListener('click', () => { void savePdfEditorChanges(); });
  elements.pdfEditorDialog.addEventListener('close', () => {
    void clearPdfEditorWorkspace();
  });
  elements.pdfEditorSaveCopyButton.addEventListener('click', () => resolvePdfEditorSaveChoice('copy'));
  elements.pdfEditorReplaceButton.addEventListener('click', () => resolvePdfEditorSaveChoice('replace'));
  elements.pdfEditorCancelSaveButton.addEventListener('click', () => resolvePdfEditorSaveChoice(null));
  elements.pdfEditorSaveDialog.addEventListener('close', () => {
    const resolve = state.pdfEditorSaveResolver;
    state.pdfEditorSaveResolver = null;
    resolve?.(null);
  });
  elements.downloadAgainButton.addEventListener('click', () => {
    if (state.lastZipBlob) triggerDownload(state.lastZipBlob, state.lastZipName || `Результат-${dateStamp()}.zip`);
  });
  const onExportOptionChange = () => {
    invalidateResults();
    updateDirectSaveOption();
    updateProcessButton();
  };
  elements.pdfEngineSelect.addEventListener('change', () => {
    const selectedEngine = elements.pdfEngineSelect.value;
    if (!isPdfEngineChoiceAvailable(selectedEngine) || selectedEngine === state.pdfEngine) {
      elements.pdfEngineSelect.value = state.pdfEngine || '';
      return;
    }
    state.pdfEngine = selectedEngine;
    invalidateResults();
    updatePrivacyNotice();
    updatePdfOptions();
    if (state.sampleFile) void loadPreview(state.sampleFile);
  });
  elements.wordPdfOption.addEventListener('change', onExportOptionChange);
  elements.powerPointPdfOption.addEventListener('change', onExportOptionChange);
  elements.keepDocxOption.addEventListener('change', onExportOptionChange);
  elements.cellFallbackOption.addEventListener('change', onExportOptionChange);
  elements.refreshPdfButton.addEventListener('click', () => { void loadCapabilities({ refresh: true }); });
  elements.directSaveOption.addEventListener('change', () => {
    invalidateResults();
    updateDirectSaveOption();
    updateProcessButton();
  });
  elements.chooseOutputDirectoryButton.addEventListener('click', async () => {
    try {
      await selectOutputDirectory();
    } catch (error) {
      if (error.name !== 'AbortError') {
        showToast(`Не удалось выбрать папку сохранения: ${error.message || (desktopApp ? 'проверьте разрешения системы.' : 'проверьте разрешения браузера.')}`, 'error');
      }
    }
  });
  elements.helpButton.addEventListener('click', () => elements.helpDialog.showModal());
  elements.helpDialog.addEventListener('click', (event) => {
    if (event.target === elements.helpDialog) elements.helpDialog.close();
  });
  document.addEventListener('keydown', (event) => {
    if ((event.key === 'Delete' || event.key === 'Backspace') && state.selectedPlacementId && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) {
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
renderPdfEditorOptions();
renderFolderSummary();
updatePrivacyNotice();
updateDirectSaveOption();
updatePreviewControls();
setPreviewSurface({ empty: true });
loadCapabilities();
window.__DOCX_SIGN_UI_READY__ = true;
