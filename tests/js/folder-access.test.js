const assert = require("node:assert");
const {
  STATES,
  createFolderAccess,
  createMemoryStore,
} = require("../../static/js/folder-access.js");

function makeHandle(name, initialPerm = "prompt", overrides = {}) {
  let perm = initialPerm;
  return {
    name,
    async queryPermission() {
      if (overrides.queryError) throw overrides.queryError;
      return perm;
    },
    async requestPermission() {
      if (overrides.requestError) throw overrides.requestError;
      perm = overrides.grantResult || "granted";
      return perm;
    },
  };
}

async function run() {
  // 1. 초기 상태: NO_HANDLE
  {
    const store = createMemoryStore();
    const fa = createFolderAccess({ store, picker: async () => makeHandle("찬송가", "granted") });
    const s0 = await fa.check();
    assert.strictEqual(s0.state, STATES.NO_HANDLE);
    assert.strictEqual(s0.name, "");

    // pick() -> GRANTED 및 저장
    const s1 = await fa.pick();
    assert.strictEqual(s1.state, STATES.GRANTED);
    assert.strictEqual(s1.name, "찬송가");
    assert.ok(await store.get("hymn-folder"));
  }

  // 2. 저장된 핸들이 있으나 권한 없음 -> NEEDS_PERMISSION -> connect() -> GRANTED
  {
    const store = createMemoryStore();
    const h = makeHandle("찬송가_백업", "prompt");
    await store.put("hymn-folder", h);

    const fa = createFolderAccess({ store });
    const s0 = await fa.check();
    assert.strictEqual(s0.state, STATES.NEEDS_PERMISSION);
    assert.strictEqual(s0.name, "찬송가_백업");

    const s1 = await fa.connect();
    assert.strictEqual(s1.state, STATES.GRANTED);
    assert.strictEqual(s1.name, "찬송가_백업");
  }

  // 3. pick() AbortError: 기존 상태 유지
  {
    const store = createMemoryStore();
    const abortErr = Object.assign(new Error("user cancelled"), { name: "AbortError" });
    const fa = createFolderAccess({
      store,
      picker: async () => {
        throw abortErr;
      },
    });
    const s = await fa.pick();
    assert.strictEqual(s.state, STATES.NO_HANDLE);
  }

  // 4. connect() NotFoundError: 핸들 삭제 후 NO_HANDLE
  {
    const store = createMemoryStore();
    const notFound = Object.assign(new Error("folder missing"), { name: "NotFoundError" });
    await store.put("hymn-folder", makeHandle("삭제된폴더", "prompt", { requestError: notFound }));

    const fa = createFolderAccess({ store });
    const s = await fa.connect();
    assert.strictEqual(s.state, STATES.NO_HANDLE);
    assert.strictEqual(await store.get("hymn-folder"), null);
  }

  // 5. adopt() & forget() & withHandle()
  {
    const store = createMemoryStore();
    const fa = createFolderAccess({ store });
    const adopted = await fa.adopt(makeHandle("임시폴더", "prompt"));
    assert.strictEqual(adopted.state, STATES.NEEDS_PERMISSION);

    let visitedName = null;
    await fa.withHandle(async (h) => {
      visitedName = h.name;
    });
    assert.strictEqual(visitedName, "임시폴더");
    assert.strictEqual(fa.state, STATES.GRANTED);

    const forgot = await fa.forget();
    assert.strictEqual(forgot.state, STATES.NO_HANDLE);
    assert.strictEqual(await store.get("hymn-folder"), null);
  }

  console.log("folder-access state machine tests passed");
}

run().catch((err) => {
  console.error(err);
  process.exit(1);
});
