async function postToLocalApp(url, options) {
  let response;
  try {
    response = await fetch(url, { method: 'POST', ...options });
  } catch {
    throw new Error('Нет связи с приложением. Проверьте, что окно Start.bat не закрыто.');
  }
  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    // Без пояснения от API отвечает не наше приложение, а обычный веб-сервер: записи на диск у него нет.
    throw Object.assign(new Error(payload.error || `Приложение не ответило на запрос (${response.status}).`), { noApi: !payload.error });
  }
  return payload;
}

/** Вложенные папки по указанному пути: { path, name, parent, folders, drives }. */
export function browseLocalFolder(path) {
  return postToLocalApp('/api/output/browse', {
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ path }),
  });
}

/**
 * Папка результата, в которую пишет сама программа, минуя браузер. Нужна там, где папка
 * не принимает временные файлы Chrome (.crswap): браузер в неё записать не может.
 */
export async function openLocalFolder(parent, source) {
  const { token, name, folder } = await postToLocalApp('/api/output/open', {
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ parent, source }),
  });
  return {
    name,
    fullPath: folder,
    /** Перечитывает всё записанное: { checked, changed: [{ path, reason }], outside }. */
    verify: () => postToLocalApp('/api/output/verify', { headers: { 'x-output-token': token } }),
    save: async (path, bytes, { attempts } = {}) => {
      const query = new URLSearchParams({ path, ...(attempts === 1 && { attempts: '1' }) });
      await postToLocalApp(`/api/output/file?${query}`, {
        headers: { 'content-type': 'application/octet-stream', 'x-output-token': token },
        body: bytes,
      });
    },
  };
}
