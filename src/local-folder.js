async function postToLocalApp(url, options) {
  let response;
  try {
    response = await fetch(url, { method: 'POST', ...options });
  } catch {
    throw new Error('Нет связи с приложением. Проверьте, что окно Start.bat не закрыто.');
  }
  const payload = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(payload.error || `Приложение не смогло записать файл (${response.status}).`);
  return payload;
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
    save: async (path, bytes, { attempts } = {}) => {
      const query = new URLSearchParams({ path, ...(attempts === 1 && { attempts: '1' }) });
      await postToLocalApp(`/api/output/file?${query}`, {
        headers: { 'content-type': 'application/octet-stream', 'x-output-token': token },
        body: bytes,
      });
    },
  };
}
