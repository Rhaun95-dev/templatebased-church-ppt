/** 브라우저에서 사용자가 고른 로컬 찬송가 폴더를 읽는다 (핸들+권한만 저장, 서버에 라이브러리 없음) */
const HYMN_FILE_RE = /^(\d+)(?:장)?[\s_-]*(.*?)\.pptx$/i;

function parseHymnFilename(name) {
  if (name.startsWith("~$")) return null;
  if (!/\.pptx$/i.test(name)) return null;
  const m = HYMN_FILE_RE.exec(name);
  if (m) return { number: parseInt(m[1], 10), title: m[2].trim() };
  return { number: null, title: name.replace(/\.pptx$/i, "") };
}

const HymnLibrary = (() => {
  const DB = "church-ppt", STORE = "handles", KEY = "hymn-folder", FILES_KEY = "hymn-files";
  const PPTX_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  const STATES = typeof FolderAccess !== "undefined"
    ? FolderAccess.STATES
    : { NO_HANDLE: "NO_HANDLE", NEEDS_PERMISSION: "NEEDS_PERMISSION", GRANTED: "GRANTED" };

  const access = typeof FolderAccess !== "undefined"
    ? FolderAccess.createFolderAccess({ dbName: DB, storeName: STORE, key: KEY, mode: "read" })
    : null;

  let byNumber = new Map();
  let folderName = "";
  let pptxCount = 0;

  const idb = () =>
    new Promise((resolve, reject) => {
      const req = indexedDB.open(DB, 1);
      req.onupgradeneeded = () => {
        if (!req.result.objectStoreNames.contains(STORE)) req.result.createObjectStore(STORE);
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });

  async function saveFilesHandle(hs) {
    try {
      const db = await idb();
      db.transaction(STORE, "readwrite").objectStore(STORE).put(hs, FILES_KEY);
    } catch (e) { /* 기억하지 못해도 동작에는 영향 없음 */ }
  }

  async function loadFilesHandle() {
    try {
      const db = await idb();
      return await new Promise((res) => {
        const r = db.transaction(STORE).objectStore(STORE).get(FILES_KEY);
        r.onsuccess = () => res(r.result || null);
        r.onerror = () => res(null);
      });
    } catch (e) { return null; }
  }

  // items: [{ name, get: () => Promise<File> }] — 파일 내용은 실제로 고른 곡만 읽는다
  function index(items) {
    byNumber = new Map();
    pptxCount = 0;
    for (const item of items) {
      if (/\.pptx$/i.test(item.name) && !item.name.startsWith("~$")) pptxCount++;
      const p = parseHymnFilename(item.name);
      if (p && p.number !== null && !byNumber.has(p.number)) {
        byNumber.set(p.number, { getFile: item.get, title: p.title });
      }
    }
  }

  async function readHandle(h) {
    const files = [];
    const walk = async (dir, depth) => {
      for await (const entry of dir.values()) {
        if (entry.kind === "file") files.push({ name: entry.name, get: () => entry.getFile() });
        else if (entry.kind === "directory" && depth < 3) await walk(entry, depth + 1);
      }
    };
    await walk(h, 0);
    folderName = h.name || "";
    index(files);
  }

  // 폴더 선택을 지원하지 않는 브라우저(핸드폰): 파일 핸들 목록을 기억한다.
  function indexFileHandles(hs) {
    folderName = `선택한 파일 ${hs.length}개`;
    index(hs.map((h) => ({
      name: h.name,
      get: async () => {
        if ((await h.queryPermission({ mode: "read" })) !== "granted" &&
            (await h.requestPermission({ mode: "read" })) !== "granted") {
          throw new Error("찬송가 파일 읽기 권한이 필요해요");
        }
        return h.getFile();
      },
    })));
  }

  async function pickFolder(onPicked) {
    if (!window.showDirectoryPicker && window.showOpenFilePicker) {
      const hs = await window.showOpenFilePicker({
        multiple: true,
        types: [{ description: "찬송가 PPT", accept: { [PPTX_TYPE]: [".pptx"] } }],
      });
      if (onPicked) onPicked();
      indexFileHandles(hs);
      saveFilesHandle(hs);
      return byNumber.size;
    }
    if (window.showDirectoryPicker && access) {
      const status = await access.pick();
      if (status.state !== STATES.GRANTED || !status.handle) {
        return byNumber.size;
      }
      if (onPicked) onPicked();
      await readHandle(status.handle);
      return byNumber.size;
    }
    return new Promise((resolve) => {  // webkitdirectory 폴백
      const input = document.createElement("input");
      input.type = "file";
      input.webkitdirectory = true;
      input.onchange = () => {
        if (onPicked) onPicked();
        const fs = [...input.files].map((f) => ({ name: f.name, get: async () => f }));
        folderName = input.files[0] && input.files[0].webkitRelativePath
          ? input.files[0].webkitRelativePath.split("/")[0]
          : "";
        index(fs);
        resolve(byNumber.size);
      };
      input.click();
    });
  }

  // 저장된 폴더 핸들 연결 (권한 팝업 필요 시 사용자 클릭 안에서 호출)
  async function connect() {
    if (!access) return false;
    const status = await access.connect();
    if (status.state !== STATES.GRANTED || !status.handle) {
      if (status.state === STATES.NO_HANDLE) {
        byNumber = new Map();
        pptxCount = 0;
        folderName = "";
      }
      return false;
    }
    await readHandle(status.handle);
    return true;
  }

  // 기존 호환 alias
  async function restore() {
    return connect();
  }

  // 이미 권한이 허용된 경우에만 조용히 복원 (권한 팝업 없이 시도, 핸들 존재 시 이름/상태 유지)
  async function restoreIfGranted() {
    try {
      if (access && window.showDirectoryPicker) {
        const status = await access.check();
        if (status.state === STATES.GRANTED && status.handle) {
          await readHandle(status.handle);
          return true;
        }
        if (status.state === STATES.NEEDS_PERMISSION && status.handle) {
          folderName = status.name || "";
          return false;
        }
      }
      // 파일 핸들 목록(핸드폰) — 이름만으로 색인하고 권한은 파일을 읽을 때 확인
      const hs = window.showDirectoryPicker ? null : await loadFilesHandle();
      if (!hs || !hs.length) return false;
      indexFileHandles(hs);
      return true;
    } catch (e) {
      return false;
    }
  }

  async function forget() {
    byNumber = new Map();
    pptxCount = 0;
    folderName = "";
    if (access) await access.forget();
  }

  return {
    STATES,
    pickFolder,
    connect,
    restore,
    restoreIfGranted,
    forget,
    find: (n) => byNumber.get(Number(n)) || null,
    get count() { return byNumber.size; },
    get ready() { return byNumber.size > 0; },
    get folderName() { return folderName || (access ? access.name : ""); },
    get pptxCount() { return pptxCount; },
    get accessState() {
      if (byNumber.size > 0) return STATES.GRANTED;
      return access ? access.state : STATES.NO_HANDLE;
    },
  };
})();

if (typeof module !== "undefined") module.exports = { parseHymnFilename };
