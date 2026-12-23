import { browseLocalFolder } from './local-folder.js';
import { siblingOutputFolderName } from './output.js';

const $ = (selector) => document.querySelector(selector);

/**
 * Окно выбора папки на диске. Стандартное окно браузера не сообщает путь, а без него записать
 * файлы может только сам браузер — через временные .crswap, которые часть папок не принимает.
 * problem — почему не подошла прежняя папка. Возвращает путь или '' при отмене. Если API недоступно, ошибка возникает до показа окна.
 */
export async function chooseLocalFolder({ startPath = '', sourceName = '', problem = '' } = {}) {
  const dialog = $('#folderDialog');
  const list = $('#folderDialogList');
  const note = $('#folderDialogNote');
  const pathInput = $('#folderDialogPath');
  const sameName = (name) => Boolean(sourceName) && name.toLowerCase() === sourceName.toLowerCase();
  let current;
  let request = 0;

  const show = (listing) => {
    current = listing;
    pathInput.value = listing.path;
    $('#folderDialogUp').disabled = !listing.parent;
    $('#folderDialogOk').disabled = false;
    $('#folderDialogDrives').replaceChildren(...(listing.drives.length > 1 ? listing.drives : []).map((drive) => {
      const button = Object.assign(document.createElement('button'), { type: 'button', textContent: drive });
      button.addEventListener('click', () => { void open(drive); });
      return button;
    }));
    let sourceItem = null;
    const items = listing.folders.map((folder) => {
      const item = document.createElement('li');
      const button = Object.assign(document.createElement('button'), { type: 'button', textContent: `📁 ${folder.name}` });
      if (sameName(folder.name)) {
        button.classList.add('is-source');
        sourceItem = item;
      }
      button.addEventListener('click', () => { void open(folder.path); });
      item.append(button);
      return item;
    });
    if (!items.length) items.push(Object.assign(document.createElement('li'), { className: 'is-empty', textContent: 'Вложенных папок нет' }));
    list.replaceChildren(...items);
    list.scrollTop = 0;
    sourceItem?.scrollIntoView({ block: 'nearest' });

    const resultName = siblingOutputFolderName(sourceName);
    note.classList.remove('is-error');
    note.textContent = sourceItem ? `Исходная папка «${sourceName}» здесь. Рядом с ней появится «${resultName}».`
      : sameName(listing.name) ? `Это исходная папка. «${resultName}» появится рядом с ней.`
        : `Здесь появится папка «${resultName}».`;
  };

  const showProblem = (message) => {
    note.classList.add('is-error');
    note.textContent = message;
  };

  const open = async (path) => {
    request += 1;
    const own = request;
    // Пока список грузится, выбрать прежнюю папку нельзя: на экране уже ждут новую.
    $('#folderDialogOk').disabled = true;
    try {
      const listing = await browseLocalFolder(path);
      if (own === request) show(listing);
    } catch (error) {
      if (own !== request) return;
      show(current);
      showProblem(error.message);
    }
  };

  // Запомненная папка могла исчезнуть (например, отключён диск) — тогда начинаем с домашней.
  const first = await browseLocalFolder(startPath).catch((error) => {
    if (!startPath || error.noApi) throw error;
    return browseLocalFolder('');
  });

  return new Promise((resolve) => {
    let chosen = '';
    $('#folderDialogUp').onclick = () => { void open(current.parent); };
    $('#folderDialogForm').onsubmit = (event) => {
      event.preventDefault();
      void open(pathInput.value);
    };
    $('#folderDialogClose').onclick = () => dialog.close();
    $('#folderDialogOk').onclick = () => {
      chosen = current.path;
      dialog.close();
    };
    dialog.addEventListener('close', () => {
      request += 1;
      resolve(chosen);
    }, { once: true });
    dialog.showModal();
    show(first);
    if (problem) showProblem(problem);
    $('#folderDialogOk').focus();
  });
}
