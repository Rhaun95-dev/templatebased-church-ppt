/**
 * 브라우저 File System Access API 폴더 핸들 + 권한 상태 머신.
 * 실제 경로 문자열 대신 DirectoryHandle을 IndexedDB에 영구 저장한다.
 */
(function (root) {
  const STATES = Object.freeze({
    NO_HANDLE: "NO_HANDLE",
    NEEDS_PERMISSION: "NEEDS_PERMISSION",
    GRANTED: "GRANTED",
  });

  function createMemoryStore() {
    const map = new Map();
    return {
      async get(key) {
        return map.has(key) ? map.get(key) : null;
      },
      async put(key, value) {
        map.set(key, value);
      },
      async delete(key) {
        map.delete(key);
      },
    };
  }

  function createIdbStore(dbName, storeName) {
    let dbPromise = null;
    const open = () => {
      if (dbPromise) return dbPromise;
      dbPromise = new Promise((resolve, reject) => {
        if (typeof indexedDB === "undefined") {
          reject(new Error("IndexedDB not available"));
          return;
        }
        const req = indexedDB.open(dbName, 1);
        req.onupgradeneeded = () => {
          const db = req.result;
          if (!db.objectStoreNames.contains(storeName)) {
            db.createObjectStore(storeName);
          }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
      return dbPromise;
    };

    return {
      async get(key) {
        const db = await open();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(storeName, "readonly");
          const req = tx.objectStore(storeName).get(key);
          req.onsuccess = () => resolve(req.result || null);
          req.onerror = () => reject(req.error);
        });
      },
      async put(key, value) {
        const db = await open();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(storeName, "readwrite");
          const req = tx.objectStore(storeName).put(value, key);
          req.onsuccess = () => resolve();
          req.onerror = () => reject(req.error);
        });
      },
      async delete(key) {
        const db = await open();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(storeName, "readwrite");
          const req = tx.objectStore(storeName).delete(key);
          req.onsuccess = () => resolve();
          req.onerror = () => reject(req.error);
        });
      },
    };
  }

  function createFolderAccess(options = {}) {
    const dbName = options.dbName || "church-ppt";
    const storeName = options.storeName || "handles";
    const key = options.key || "hymn-folder";
    const mode = options.mode || "read";
    const store = options.store || (typeof indexedDB !== "undefined" ? createIdbStore(dbName, storeName) : createMemoryStore());
    const picker = options.picker || (() => {
      if (typeof window === "undefined" || typeof window.showDirectoryPicker !== "function") {
        const err = new Error("이 브라우저는 폴더 선택을 지원하지 않아요");
        err.name = "NotSupportedError";
        throw err;
      }
      return window.showDirectoryPicker({
        mode,
        ...(currentHandle ? { startIn: currentHandle } : {}),
      });
    });

    let currentHandle = null;
    let currentState = STATES.NO_HANDLE;

    const snapshot = () => ({
      state: currentState,
      handle: currentHandle,
      name: currentHandle ? currentHandle.name || "" : "",
    });

    async function queryPerm(h) {
      if (!h || typeof h.queryPermission !== "function") return "prompt";
      return h.queryPermission({ mode });
    }

    async function requestPerm(h) {
      if (!h || typeof h.requestPermission !== "function") return "granted";
      return h.requestPermission({ mode });
    }

    async function safeGet() {
      try {
        return await store.get(key);
      } catch (e) {
        return null;
      }
    }

    async function safePut(value) {
      try {
        await store.put(key, value);
      } catch (e) {
        // 저장 실패해도 현재 세션에서는 계속 동작한다
      }
    }

    async function safeDelete() {
      try {
        await store.delete(key);
      } catch (e) {
        // 삭제 실패 무시
      }
    }

    async function check() {
      const h = currentHandle || (await safeGet());
      if (!h) {
        currentHandle = null;
        currentState = STATES.NO_HANDLE;
        return snapshot();
      }
      currentHandle = h;
      try {
        const perm = await queryPerm(h);
        currentState = perm === "granted" ? STATES.GRANTED : STATES.NEEDS_PERMISSION;
      } catch (e) {
        if (e && e.name === "NotFoundError") {
          await forget();
        } else {
          currentState = STATES.NEEDS_PERMISSION;
        }
      }
      return snapshot();
    }

    async function pick() {
      try {
        const h = await picker();
        if (!h) return snapshot();
        currentHandle = h;
        await safePut(h);
        const perm = await queryPerm(h);
        currentState = perm === "granted" ? STATES.GRANTED : STATES.NEEDS_PERMISSION;
        return snapshot();
      } catch (e) {
        if (e && e.name === "AbortError") {
          return snapshot();
        }
        throw e;
      }
    }

    async function connect() {
      const h = currentHandle || (await safeGet());
      if (!h) {
        currentHandle = null;
        currentState = STATES.NO_HANDLE;
        return snapshot();
      }
      currentHandle = h;
      try {
        let perm = await queryPerm(h);
        if (perm !== "granted") {
          perm = await requestPerm(h);
        }
        currentState = perm === "granted" ? STATES.GRANTED : STATES.NEEDS_PERMISSION;
        return snapshot();
      } catch (e) {
        if (e && e.name === "AbortError") {
          currentState = STATES.NEEDS_PERMISSION;
          return snapshot();
        }
        if (e && e.name === "NotFoundError") {
          await forget();
          return snapshot();
        }
        throw e;
      }
    }

    async function adopt(h) {
      if (!h) {
        await forget();
        return snapshot();
      }
      currentHandle = h;
      await safePut(h);
      try {
        const perm = await queryPerm(h);
        currentState = perm === "granted" ? STATES.GRANTED : STATES.NEEDS_PERMISSION;
      } catch (e) {
        currentState = STATES.NEEDS_PERMISSION;
      }
      return snapshot();
    }

    async function forget() {
      currentHandle = null;
      currentState = STATES.NO_HANDLE;
      await safeDelete();
      return snapshot();
    }

    async function withHandle(fn) {
      const status = currentState === STATES.GRANTED && currentHandle
        ? snapshot()
        : await connect();
      if (status.state !== STATES.GRANTED || !status.handle) {
        return null;
      }
      try {
        return await fn(status.handle);
      } catch (e) {
        if (e && e.name === "NotFoundError") {
          await forget();
          throw e;
        }
        throw e;
      }
    }

    return {
      STATES,
      check,
      pick,
      connect,
      adopt,
      forget,
      withHandle,
      get state() {
        return currentState;
      },
      get handle() {
        return currentHandle;
      },
      get name() {
        return currentHandle ? currentHandle.name || "" : "";
      },
    };
  }

  const FolderAccess = {
    STATES,
    createFolderAccess,
    createMemoryStore,
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = FolderAccess;
  } else {
    root.FolderAccess = FolderAccess;
  }
})(typeof globalThis !== "undefined" ? globalThis : window);
