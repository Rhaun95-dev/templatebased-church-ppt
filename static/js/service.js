/**
 * ══════════════════════════════════════════════════
 * State & Core Business Logic (API Services)
 * ══════════════════════════════════════════════════
 */

// 설정에 저장된 슬롯 정보로 '생성' 탭용 슬롯 객체 생성
function createGenSlot(s, i) {
  return {
    id: Date.now() + i,
    name: s.name,
    after_slide_index: s.after_slide_index,
    hymn_number: "",
    hymn_title: "",
    upload_file: null,
    skip: !!s.default_skip, // 설정에서 '기본 스킵'으로 지정된 슬롯은 스킵 상태로 시작
  };
}

const SLIDE_DEFAULT_KEYS = [
  "choir_title_idx",
  "choir_lyrics_idx",
  "scripture_title_idx",
  "scripture_lyrics_idx",
  "extra_verse_slide_idx",
];

// 저장된(또는 가져온) 값에서 알려진 항목만 골라 설정 객체를 만든다
function normalizeConfig(raw) {
  const src = raw && typeof raw === "object" ? raw : {};
  const hymn_slots = (Array.isArray(src.hymn_slots) ? src.hymn_slots : [])
    .filter(
      (s) =>
        s &&
        typeof s.name === "string" &&
        Number.isInteger(s.after_slide_index),
    )
    .map((s) => ({
      name: s.name,
      after_slide_index: s.after_slide_index,
      ...(s.default_skip ? { default_skip: true } : {}),
    }));
  const defaults = src.slide_defaults || {};
  const slide_defaults = {};
  for (const k of SLIDE_DEFAULT_KEYS) {
    slide_defaults[k] = Number.isInteger(defaults[k]) ? defaults[k] : null;
  }
  return { hymn_slots, slide_defaults };
}

let state = {
  config: normalizeConfig(null),
  genSlots: [],
  bibleMeta: { books: [], abbr_to_id: {} },
  scriptureKey: "", // 마지막으로 조회한 책|장|시작절|끝절 (같은 입력이면 재조회 생략)
  scriptureVerses: [],
  scriptureRef: "",
  scriptureBookName: "",
  scriptureChapter: "",
  scriptureVerseStart: "",
  scriptureVerseEnd: "",
  extraVerses: [], // [{id, slide_index, ref, book_name, chapter, verse_start, verse_end, verses:[]}]
};

let hymnSearchTimers = {};
let previewTimer = null;
let bookDropdownState = {}; // keyed by dropdownId: { matches, activeIndex, statusId }

// 설정(찬송가 슬롯·슬라이드 번호 기본값)은 이 브라우저의 localStorage에만 저장한다
const CONFIG_CACHE_KEY = "church-ppt-config";

function readCachedConfig() {
  try {
    const raw = localStorage.getItem(CONFIG_CACHE_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function writeCachedConfig(cfg) {
  try {
    localStorage.setItem(CONFIG_CACHE_KEY, JSON.stringify(cfg));
    return true;
  } catch (e) {
    return false;
  }
}

async function loadConfig() {
  const cached = readCachedConfig();
  if (cached) return normalizeConfig(cached);
  let seed = null;
  try {
    const res = await fetch("/static/default-config.json");
    if (res.ok) seed = await res.json();
  } catch (e) {
    // 기본 설정을 못 받으면 빈 설정으로 시작
  }
  const cfg = normalizeConfig(seed);
  writeCachedConfig(cfg);
  return cfg;
}

// 애플리케이션 초기 데이터 바인딩
async function init() {
  try {
    const s = await (await fetch("/api/session")).json();
    if (s.auth_required && !s.authenticated) {
      showLogin();
      return;
    }

    // 설정은 이 브라우저의 localStorage에서 읽는다.
    // 처음 접속한 브라우저는 배포본의 기본 설정(static/default-config.json)으로 시작해 한 번 저장한다.
    state.config = await loadConfig();
    if (state.config.hymn_slots.length > 0) {
      sortCfgSlots();
      state.genSlots = state.config.hymn_slots.map(createGenSlot);
      renderCfgSlots();
    }
    renderSlots();

    // 캐싱된 슬라이드 번호 기본값 적용 (성가대/성경구절/추가구절)
    applySlideDefaults();

    // 성가대 가사 입력칸을 더 길게, 성경책 입력을 한국어 기본으로
    applyInputUxDefaults();

    // 성경책 자동완성 드롭다운 키보드 탐색(↑/↓/Enter) 연결
    setupBookInputKeyboardNav();

    // 성경 구절 입력값에 맞춰 표시 배지 갱신
    setupScriptureRefBadge();

    // 성경 데이터 메타 정보 로드
    const bm = await apiFetch("/api/bible-meta");
    state.bibleMeta = await bm.json();
  } catch (e) {
    console.warn("초기 데이터 로드 실패 (Bible-Meta)", e);
  }
}

// 설정 탭: 선택한 템플릿 파일 이름 표시 (파일은 서버에 저장하지 않음)
function updateTemplateStatus(errorText) {
  const disp = $("cfg-template-display");
  if (disp) disp.value = TemplateLibrary.ready ? TemplateLibrary.name : "";
  if (errorText) {
    showAlertMessage("cfg-template-status", "❌ " + errorText, "var(--danger)");
  } else if (TemplateLibrary.ready) {
    showAlertMessage("cfg-template-status", "✓ " + TemplateLibrary.name, "var(--success)");
  } else {
    showAlertMessage("cfg-template-status", "템플릿 파일이 선택되지 않았어요", "var(--muted)");
  }
}

async function chooseTemplateFile() {
  try {
    const name = await TemplateLibrary.pick();
    if (!/\.pptx$/i.test(name)) {
      updateTemplateStatus(".pptx 파일을 선택하세요");
      return;
    }
    updateTemplateStatus();
  } catch (e) {
    if (e.name !== "AbortError") updateTemplateStatus(e.message);
  }
}

// 찬송가 폴더 상태를 설정 탭과 생성 탭 두 곳에 표시
function updateHymnStatus(errorText) {
  const accessState = HymnLibrary.accessState;
  const connectBtns = [$("hymn-connect-btn"), $("cfg-hymn-connect-btn")];
  const needsPerm = accessState === "NEEDS_PERMISSION";
  connectBtns.forEach((btn) => {
    if (btn) btn.style.display = needsPerm ? "" : "none";
  });

  let text, color;
  if (errorText) {
    text = "❌ " + errorText;
    color = "var(--danger)";
  } else if (HymnLibrary.ready) {
    const extra = HymnLibrary.pptxCount - HymnLibrary.count;
    text = `✓ 📁 ${HymnLibrary.folderName || "선택한 폴더"} — 번호 인식 ${HymnLibrary.count}곡` +
      (extra > 0 ? ` (번호 없는 파일 ${extra}개 제외)` : "");
    color = "var(--success)";
  } else if (needsPerm) {
    text = `📁 ${HymnLibrary.folderName || "저장된 폴더"} — 권한이 필요해요 ([기존 폴더 연결]을 눌러주세요)`;
    color = "var(--ink)";
  } else {
    text = !window.showDirectoryPicker && window.showOpenFilePicker
      ? "찬송가 파일을 선택하세요 (폴더 안 .pptx 파일을 전체 선택하면 다음부터 기억해요)"
      : "찬송가 폴더가 연결되지 않았어요 ([경로 변경]으로 폴더를 선택하세요)";
    color = "var(--muted)";
  }
  showAlertMessage("hymn-lib-status", text, color);
  showAlertMessage("hymn-bar-status", text, color);
  const disp = $("cfg-hymn-folder-display");
  if (disp) disp.value = HymnLibrary.folderName || "";
}

// 저장된 찬송가 폴더 핸들 연결 (사용자 클릭 안에서 권한 1회 요청)
async function connectHymnFolder() {
  try {
    showAlertMessage("hymn-lib-status", "폴더 연결 중...", "var(--ink)");
    showAlertMessage("hymn-bar-status", "폴더 연결 중...", "var(--ink)");
    const ok = await HymnLibrary.connect();
    if (!ok) {
      updateHymnStatus(
        HymnLibrary.accessState === "NO_HANDLE"
          ? "저장된 폴더를 찾을 수 없어요. [경로 변경]으로 다시 선택해주세요"
          : null,
      );
      return;
    }
    updateHymnStatus(HymnLibrary.ready ? null : "이 폴더에서 '번호_제목.pptx' 파일을 찾지 못했어요");
  } catch (e) {
    if (e.name === "NotFoundError") {
      updateHymnStatus("폴더가 이동되거나 삭제됐어요. [경로 변경]으로 다시 선택해주세요");
    } else if (e.name !== "AbortError") {
      updateHymnStatus(e.message);
    } else {
      updateHymnStatus();
    }
  }
}

// 브라우저 찬송가 폴더 선택 (경로 변경 시 기존 핸들 덮어쓰기)
async function chooseHymnFolder() {
  try {
    await HymnLibrary.pickFolder(() => {
      showAlertMessage("hymn-lib-status", "폴더 읽는 중...", "var(--ink)");
      showAlertMessage("hymn-bar-status", "폴더 읽는 중...", "var(--ink)");
    });
    updateHymnStatus(
      HymnLibrary.ready || HymnLibrary.accessState === "NO_HANDLE"
        ? null
        : "이 폴더에서 '번호_제목.pptx' 파일을 찾지 못했어요",
    );
  } catch (e) {
    if (e.name !== "AbortError") updateHymnStatus(e.message);
  }
}
// 설정에 캐싱된 슬라이드 번호 기본값을 관련 입력칸에 채워 넣기
function applySlideDefaults() {
  const sd = state.config.slide_defaults || {};
  const fillIfEmpty = (id, val) => {
    const el = $(id);
    if (el && !el.value && (val || val === 0)) el.value = val;
  };
  fillIfEmpty("choir-title-idx", sd.choir_title_idx);
  fillIfEmpty("choir-lyrics-idx", sd.choir_lyrics_idx);
  fillIfEmpty("sc-title-idx", sd.scripture_title_idx);
  fillIfEmpty("sc-lyrics-idx", sd.scripture_lyrics_idx);
  fillIfEmpty("ev-slide-idx", sd.extra_verse_slide_idx);
}

// 성가대 가사 textarea 높이 확장 및 성경책 입력 한국어 기본 설정
// (전용 CSS/HTML 파일이 없어 JS에서 처리 - 스타일시트가 있다면 그쪽에서
//  직접 처리하는 편이 더 깔끔합니다)
function applyInputUxDefaults() {
  const lyrics = $("choir-lyrics");
  if (lyrics) {
    lyrics.style.minHeight = "220px";
    if (!lyrics.rows || lyrics.rows < 10) lyrics.rows = 10;
  }
  // 성경 구절 입력칸은 항상 빈 상태로 시작 (브라우저 폼 복원/자동완성 방지)
  ["sc-book", "sc-chapter", "sc-verse-start", "sc-verse-end"].forEach((id) => {
    const el = $(id);
    if (!el) return;
    el.setAttribute("autocomplete", "off");
    el.value = "";
  });
  const scBookStatus = $("sc-book-status");
  if (scBookStatus) scBookStatus.textContent = "";
  updateScriptureRefBadge();

  ["sc-book", "ev-book"].forEach((id) => {
    const el = $(id);
    if (!el) return;
    el.setAttribute("lang", "ko");
    if (!el.placeholder) el.placeholder = "예: 창세기";
  });
  ["sc-verse-end", "ev-verse-end"].forEach((id) => {
    const el = $(id);
    if (!el) return;
    if (!el.placeholder) el.placeholder = "선택 (미입력시 시작절과 동일)";
  });
}

// 자동완성 드롭다운 닫기 공통 처리
function closeBookDropdown(dropdownId) {
  const dd = $(dropdownId);
  if (dd) dd.style.display = "none";
  bookDropdownState[dropdownId] = null;
}

// 성경 책이름 입력 시 자동완성 로직
function onScriptureBookInput(val, dropdownId, statusId) {
  const status = $(statusId);
  if (!val || val.length < 1) {
    closeBookDropdown(dropdownId);
    status.textContent = "";
    return;
  }
  const books = state.bibleMeta.books || [];
  const matches = books
    .filter((b) => b.abbr.startsWith(val) || b.name.includes(val))
    .slice(0, 8);
  if (!matches.length) {
    closeBookDropdown(dropdownId);
    status.textContent = "";
    return;
  }
  bookDropdownState[dropdownId] = { matches, activeIndex: -1, statusId };
  renderBookDropdown(dropdownId);
  $(dropdownId).style.display = "block";
}

// 자동완성 드롭다운 렌더링 (키보드 활성 항목 하이라이트 포함)
function renderBookDropdown(dropdownId) {
  const dd = $(dropdownId);
  const entry = bookDropdownState[dropdownId];
  if (!dd || !entry) return;
  dd.innerHTML = "";
  entry.matches.forEach((b, i) => {
    const active = i === entry.activeIndex;
    const item = document.createElement("div");
    item.dataset.idx = i;
    item.className =
      "flex cursor-pointer gap-2 border-b border-line px-3 py-2 text-[13px]" +
      (active ? " bg-brand-soft" : "");
    item.innerHTML = `<span class="min-w-9 font-semibold text-ink">${b.abbr}</span>
      <span class="text-ink">${b.name}</span>`;
    item.onmousedown = (e) => {
      e.preventDefault();
      selectBook(dropdownId, i);
    };
    dd.appendChild(item);
  });
}

// 자동완성 항목 선택 공통 처리 (마우스 클릭 / 키보드 Enter 공용)
function selectBook(dropdownId, idx) {
  const entry = bookDropdownState[dropdownId];
  if (!entry || !entry.matches[idx]) return;
  const b = entry.matches[idx];
  const inputId = dropdownId.replace("-dropdown", "");
  const status = $(entry.statusId);
  const input = $(inputId);
  if (input) input.value = b.abbr;
  if (status) {
    status.textContent = "✓ " + b.name;
    status.style.color = "var(--success)";
  }
  closeBookDropdown(dropdownId);
  if (inputId === "sc-book") updateScriptureRefBadge();
}

// 성경책 입력칸에서 ↑/↓로 항목 이동, Enter로 선택, Esc로 닫기
function onBookInputKeydown(e, dropdownId) {
  const entry = bookDropdownState[dropdownId];
  const dd = $(dropdownId);
  if (!entry || !dd || dd.style.display === "none") return;
  if (e.key === "ArrowDown") {
    e.preventDefault();
    entry.activeIndex = Math.min(
      entry.activeIndex + 1,
      entry.matches.length - 1,
    );
    renderBookDropdown(dropdownId);
    scrollActiveBookIntoView(dropdownId);
  } else if (e.key === "ArrowUp") {
    e.preventDefault();
    entry.activeIndex = Math.max(entry.activeIndex - 1, 0);
    renderBookDropdown(dropdownId);
    scrollActiveBookIntoView(dropdownId);
  } else if (e.key === "Enter") {
    if (entry.activeIndex >= 0) {
      e.preventDefault();
      selectBook(dropdownId, entry.activeIndex);
    }
  } else if (e.key === "Escape") {
    closeBookDropdown(dropdownId);
  }
}

function scrollActiveBookIntoView(dropdownId) {
  const dd = $(dropdownId);
  const entry = bookDropdownState[dropdownId];
  if (!dd || !entry) return;
  const activeEl = dd.querySelector(`[data-idx="${entry.activeIndex}"]`);
  if (activeEl) activeEl.scrollIntoView({ block: "nearest" });
}

// 성경책 입력칸(sc-book, ev-book)에 키보드 탐색 리스너 연결
function setupBookInputKeyboardNav() {
  ["sc-book", "ev-book"].forEach((inputId) => {
    const el = $(inputId);
    if (!el) return;
    el.addEventListener("keydown", (e) =>
      onBookInputKeydown(e, inputId + "-dropdown"),
    );
  });
}

// 성경 구절 API 공용 호출 (기본 구절 / 추가 구절에서 공유)
function fetchBibleVerses(bookAbbr, chapter, verseStart, verseEnd) {
  return postJSON("/api/bible", {
    book_abbr: bookAbbr,
    chapter: parseInt(chapter),
    verse_start: parseInt(verseStart),
    verse_end: parseInt(verseEnd),
  });
}

// 기본 성경 구절 입력값 읽기 (불완전하면 null)
function readScriptureInput() {
  const book = $("sc-book").value.trim();
  const chapter = $("sc-chapter").value;
  const verseStart = $("sc-verse-start").value;
  const verseEnd = $("sc-verse-end").value || verseStart; // 끝절 미입력 시 시작절과 동일(한 절)로 처리
  if (!book || !chapter || !verseStart) return null;
  return { book, chapter, verseStart, verseEnd };
}

// 입력값을 "사사기 5:11-16" 형태로 표시 (구절 조회 없이 입력 상태만 반영)
function updateScriptureRefBadge() {
  const input = readScriptureInput();
  const box = $("sc-preview");
  if (!input) {
    box.style.display = "none";
    return;
  }
  const bookMeta = (state.bibleMeta.books || []).find(
    (b) => b.abbr === input.book || b.name === input.book,
  );
  const bookName = bookMeta ? bookMeta.name : input.book;
  const range =
    input.verseEnd === input.verseStart
      ? input.verseStart
      : `${input.verseStart}-${input.verseEnd}`;
  $("sc-ref-badge").textContent = `${bookName} ${input.chapter}:${range}`;
  box.style.display = "block";
}

// 책·장·절 입력 변경 시 배지 갱신
function setupScriptureRefBadge() {
  ["sc-book", "sc-chapter", "sc-verse-start", "sc-verse-end"].forEach((id) => {
    $(id).addEventListener("input", updateScriptureRefBadge);
    $(id).addEventListener("input", scheduleScriptureValidation);
  });
}

// 입력한 구절이 실제로 있는지 확인해 빨간 글씨로 알린다 (입력 멈춘 뒤 조회)
let scriptureValidateTimer = null;
let scriptureValidateSeq = 0;

function scheduleScriptureValidation() {
  clearTimeout(scriptureValidateTimer);
  scriptureValidateSeq++;
  showAlertMessage("sc-verse-status", "", "var(--danger)");
  scriptureValidateTimer = setTimeout(validateScriptureInput, 400);
}

async function validateScriptureInput() {
  const input = readScriptureInput();
  if (!input) return;
  const seq = scriptureValidateSeq;
  let message = "";
  try {
    const data = await fetchBibleVerses(input.book, input.chapter, input.verseStart, input.verseEnd);
    message = verseRangeProblem(data, input.verseStart, input.verseEnd);
  } catch (e) {
    return; // 조회 실패(네트워크 등)는 생성 시점에 다시 확인됨
  }
  if (seq !== scriptureValidateSeq) return; // 그 사이 입력이 바뀜
  showAlertMessage("sc-verse-status", message, "var(--danger)");
}

// 조회 결과가 요청한 범위와 다르면 안내 문구, 정상이면 빈 문자열
function verseRangeProblem(data, verseStart, verseEnd) {
  const start = parseInt(verseStart);
  const end = parseInt(verseEnd);
  if (end < start) return "❌ 끝 절은 시작 절보다 같거나 커야 해요";
  if (data.error) return "❌ " + data.error;
  if (data.verses.length < end - start + 1) {
    if (end <= data.max_verse) {
      const have = new Set(data.verses.map((v) => v.num));
      const missing = [];
      for (let n = start; n <= end; n++) if (!have.has(n)) missing.push(n);
      return `❌ ${data.book_name} ${data.chapter}장에 ${missing.join(", ")}절이 없어요 (있는 구절만 생성돼요)`;
    }
    return `❌ ${data.book_name} ${data.chapter}장은 ${data.max_verse}절까지 있어요 (있는 구절만 생성돼요)`;
  }
  return "";
}

// 구절 본문 로드 — 같은 입력이면 이전 결과를 재사용, 입력이 바뀌었으면 다시 조회
async function loadScriptureForInput(input) {
  const key = [input.book, input.chapter, input.verseStart, input.verseEnd].join("|");
  if (state.scriptureKey === key) return;
  const data = await fetchBibleVerses(input.book, input.chapter, input.verseStart, input.verseEnd);
  if (data.error) throw new Error(data.error);
  state.scriptureKey = key;
  state.scriptureVerses = data.verses;
  state.scriptureRef = data.ref;
  state.scriptureBookName = data.book_name;
  state.scriptureChapter = data.chapter;
  state.scriptureVerseStart = data.verse_start;
  state.scriptureVerseEnd = data.verse_end;
}

// 추가 성경 구절 로직
async function addExtraVerse() {
  const slideIdx = $("ev-slide-idx").value;
  const book = $("ev-book").value.trim();
  const ch = $("ev-chapter").value;
  const vsS = $("ev-verse-start").value;
  const vsEraw = $("ev-verse-end").value;
  const vsE = vsEraw || vsS; // 끝절 미입력 시 시작절과 동일(한 절)로 처리
  const status = $("ev-add-status");

  if (!slideIdx) {
    showAlertMessage(
      "ev-add-status",
      "❌ 설정의 성경 구절 슬롯 설정에서 추가 구절 슬라이드 번호를 입력하세요",
      "var(--danger)",
    );
    return;
  }
  if (!book || !ch || !vsS) {
    showAlertMessage(
      "ev-add-status",
      "❌ 책·장·시작절을 입력하세요",
      "var(--danger)",
    );
    return;
  }
  status.textContent = "불러오는 중...";
  status.style.color = "var(--ink)";
  try {
    const data = await fetchBibleVerses(book, ch, vsS, vsE);
    if (data.error) {
      showAlertMessage("ev-add-status", "❌ " + data.error, "var(--danger)");
      return;
    }

    state.extraVerses.push({
      id: Date.now(),
      slide_index: parseInt(slideIdx) - 1,
      ref: data.ref,
      book_name: data.book_name,
      verses: data.verses,
      chapter: data.chapter,
    });
    const problem = verseRangeProblem(data, vsS, vsE);
    if (problem) {
      showAlertMessage("ev-add-status", problem.replace("❌", "⚠ " + data.ref + " 추가됨 ·"), "var(--danger)");
    } else {
      showAlertMessage("ev-add-status", `✓ ${data.ref} 추가됨`, "var(--success)");
    }

    ["ev-book", "ev-chapter", "ev-verse-start", "ev-verse-end"].forEach(
      (id) => {
        $(id).value = "";
      },
    );
    $("ev-book-status").textContent = "";
    renderExtraVerseList();
  } catch (e) {
    showAlertMessage("ev-add-status", "❌ " + e.message, "var(--danger)");
  }
}

function renderExtraVerseList() {
  const listEl = $("ev-list");
  listEl.innerHTML = "";
  if (!state.extraVerses.length) return;
  state.extraVerses.forEach((ev, idx) => {
    const div = document.createElement("div");
    div.className = "ev-item";
    div.innerHTML = `
      <div class="ev-item-info">
        <div class="ev-item-ref">${ev.ref}</div>
        <div class="ev-item-slide">슬라이드 ${ev.slide_index + 1} · ${
          ev.verses.length
        }절 · ${Math.ceil(ev.verses.length / 2)}장 분할</div>
      </div>
      <button class="btn btn-danger" onclick="removeExtraVerse(${idx})">✕</button>
    `;
    listEl.appendChild(div);
  });
}

function removeExtraVerse(idx) {
  state.extraVerses.splice(idx, 1);
  renderExtraVerseList();
}

// 생성 탭 찬송가 슬롯 관리
function renderSlots() {
  const list = $("slot-list");
  list.innerHTML = "";

  if (state.genSlots.length === 0) {
    list.innerHTML =
      '<p class="p-4 text-center text-[13px] text-ink">+ 아래에서 슬롯을 추가하세요</p>';
    return;
  }

  state.genSlots.forEach((slot, idx) => {
    const div = document.createElement("div");
    div.className = "slot-item" + (slot.skip ? " skipped" : "");
    div.innerHTML = `
      <div class="slot-head">
        <div class="slot-label">${slot.name}</div>
        <div class="after-slide">슬라이드 ${slot.after_slide_index + 1} 이후</div>
      </div>
      <div class="slot-hymn-search">
        <input type="number" placeholder="번호" value="${
          slot.hymn_number || ""
        }"
          oninput="onHymnNumberInput(${idx}, this.value)" ${
            slot.skip ? "disabled" : ""
          } min="1" max="999">
        <div class="hymn-title-display ${
          slot.hymn_title === "없음"
            ? "not-found"
            : slot.hymn_title
              ? "found"
              : ""
        }">
          ${slot.hymn_title || ""}
        </div>
        <label class="mb-0 cursor-pointer" title="파일 직접 업로드">
          <input type="file" accept=".ppt,.pptx,application/vnd.ms-powerpoint,application/vnd.openxmlformats-officedocument.presentationml.presentation" class="hidden"
            onchange="uploadHymnFile(${idx}, this)" ${
              slot.skip ? "disabled" : ""
            }>
          <span class="btn btn-outline btn-sm">📎 파일</span>
        </label>
      </div>
      <label class="skip-toggle">
        <input type="checkbox" ${
          slot.skip ? "checked" : ""
        } onchange="toggleSkip(${idx})"> 스킵
      </label>
      <button class="btn btn-danger max-sm:hidden" onclick="removeSlot(${idx})">✕</button>
    `;
    list.appendChild(div);
  });
}

async function uploadHymnFile(idx, input) {
  const file = input.files[0];
  if (!file) return;
  const name = file.name.toLowerCase();
  if (!name.endsWith(".ppt") && !name.endsWith(".pptx")) {
    alert("업로드 실패: ppt 또는 pptx 파일만 업로드 가능합니다");
    return;
  }
  // 파일은 브라우저에만 보관하고, PPT 생성 요청 시 함께 전송
  state.genSlots[idx].upload_file = file;
  state.genSlots[idx].hymn_number = "";
  state.genSlots[idx].hymn_title = "📎 " + file.name;
  renderSlots();
}

async function onHymnNumberInput(idx, value) {
  state.genSlots[idx].hymn_number = value;
  state.genSlots[idx].hymn_title = "";
  state.genSlots[idx].upload_file = null;
  clearTimeout(hymnSearchTimers[idx]);
  if (!value) {
    renderSlots();
    return;
  }
  hymnSearchTimers[idx] = setTimeout(async () => {
    const slot = state.genSlots[idx];
    if (!HymnLibrary.ready) {
      slot.hymn_title = "찬송가 폴더를 먼저 선택하세요";
    } else {
      const hit = HymnLibrary.find(value);
      slot.hymn_title = hit ? hit.title : "없음";
      if (!hit) console.warn("찬송가 없음:", value, "인덱스:", HymnLibrary.count, "곡");
      try {
        const file = hit ? await hit.getFile() : null;
        if (slot.hymn_number === value) slot.upload_file = file;  // 그 사이 번호가 바뀌었으면 버린다
      } catch (e) {
        slot.hymn_title = "❌ 파일을 읽지 못했어요";
      }
    }
    renderSlots();
  }, 400);
}

function toggleSkip(idx) {
  state.genSlots[idx].skip = !state.genSlots[idx].skip;
  renderSlots();
}
function removeSlot(idx) {
  state.genSlots.splice(idx, 1);
  renderSlots();
}
function addSlot() {
  const name = $("new-slot-name").value.trim();
  const after = $("new-slot-after").value;
  if (!name || !after) {
    alert("이름과 슬라이드 번호를 입력해주세요");
    return;
  }
  state.genSlots.push({
    id: Date.now(),
    name,
    after_slide_index: parseInt(after) - 1,
    hymn_number: "",
    hymn_title: "",
    skip: false,
  });
  $("new-slot-name").value = "";
  $("new-slot-after").value = "";
  renderSlots();
}

// 성가대 가사 실시간 미리보기 연산
function autoPreviewChoir() {
  clearTimeout(previewTimer);
  previewTimer = setTimeout(() => {
    const text = $("choir-lyrics").value.trim();
    const previewDiv = $("choir-preview");
    const listEl = $("choir-preview-list");

    if (!text) {
      previewDiv.style.display = "none";
      return;
    }

    const paragraphs = text
      .split(/\n\s*\n/)
      .map((p) => p.trim())
      .filter((p) => p);
    listEl.innerHTML = "";
    paragraphs.forEach((para, i) => {
      const div = document.createElement("div");
      div.className = "preview-slide-card";
      div.innerHTML = `<div class="slide-no">슬라이드 ${
        i + 1
      }</div><div class="slide-content">${para}</div>`;
      listEl.appendChild(div);
    });
    previewDiv.style.display = "block";
    listEl.style.display = "none";
    $("choir-preview-close").style.display = "none";
  }, 300);
}

// 통합 고기능 PPT 생성 요청 처리
async function generatePPT() {
  // 설정 탭에서 고른 템플릿 파일 (권한 확인이 필요할 수 있어 클릭 직후에 읽는다)
  // 찬송가 번호 슬롯이 있는데 폴더 권한이 필요하면 생성 클릭 직후 1회만 권한 요청
  const needsHymnFolder = state.genSlots.some(
    (s) => !s.skip && s.hymn_number && !s.upload_file,
  );
  if (needsHymnFolder && HymnLibrary.accessState === "NEEDS_PERMISSION") {
    try {
      const ok = await HymnLibrary.connect();
      updateHymnStatus();
      if (!ok) {
        showAlert("generate-alert", "찬송가 폴더 연결 권한이 필요해요", "error");
        return;
      }
    } catch (e) {
      updateHymnStatus(e.name === "NotFoundError" ? "폴더가 이동되거나 삭제됐어요. [경로 변경]으로 다시 선택해주세요" : null);
      if (e.name !== "AbortError") {
        showAlert("generate-alert", "찬송가 폴더를 연결하지 못했어요: " + e.message, "error");
      }
      return;
    }
  }

  let templateFile = null;
  try {
    templateFile = await TemplateLibrary.getFile();
  } catch (e) {
    showAlert("generate-alert", "템플릿 파일을 읽지 못했어요: " + e.message, "error");
    return;
  }
  if (!templateFile) {
    showAlert("generate-alert", "설정 탭에서 템플릿 파일을 선택해주세요", "error");
    return;
  }

  const choirEnabled = $("choir-enabled").checked;
  const lyricsIdx = $("choir-lyrics-idx").value;
  const lyrics = $("choir-lyrics").value.trim();
  const titleIdx = $("choir-title-idx").value;
  if (choirEnabled) {
    if (!lyricsIdx) {
      showAlert(
        "generate-alert",
        "설정의 성가대 슬롯 설정에서 가사 템플릿 슬라이드 번호를 입력해주세요",
        "error",
      );
      return;
    }
    if (!lyrics) {
      showAlert("generate-alert", "성가대 가사를 입력해주세요", "error");
      return;
    }
  }

  const scriptureEnabled = $("scripture-enabled").checked;
  const scTitleIdx = $("sc-title-idx").value;
  const scLyricsIdx = $("sc-lyrics-idx").value;
  const scriptureInput = scriptureEnabled ? readScriptureInput() : null;
  if (scriptureEnabled) {
    if (!scLyricsIdx) {
      showAlert(
        "generate-alert",
        "설정의 성경 구절 슬롯 설정에서 구절 템플릿 슬라이드 번호를 입력해주세요",
        "error",
      );
      return;
    }
    if (!scriptureInput) {
      showAlert(
        "generate-alert",
        "성경 구절의 책·장·시작절을 입력해주세요",
        "error",
      );
      return;
    }
  }

  $("gen-loading").style.display = "block";
  $("generate-alert").innerHTML = "";

  try {
    // 입력된 구절을 생성 시점에 읽어서 본문 확보 (이미 같은 입력으로 받았다면 재사용)
    if (scriptureInput) await loadScriptureForInput(scriptureInput);

    const formData = new FormData();
    formData.append("template", templateFile, templateFile.name);
    const payload = {
      hymn_slots: state.genSlots.map((s, i) => {
        let upload_key = null;
        if (s.upload_file) {
          upload_key = "hymn_file_" + i;
          formData.append(upload_key, s.upload_file);
        }
        return {
          name: s.name,
          after_slide_index: s.after_slide_index,
          hymn_number: s.hymn_number,
          upload_key,
          skip: s.skip,
        };
      }),
      choir: choirEnabled
        ? {
            title_slide_index: titleIdx ? parseInt(titleIdx) - 1 : null,
            lyrics_slide_index: lyricsIdx ? parseInt(lyricsIdx) - 1 : null,
            song_title: $("choir-song-title").value.trim(),
            lyrics,
            skip: false,
          }
        : null,
      scripture: scriptureEnabled
        ? {
            title_slide_index: scTitleIdx ? parseInt(scTitleIdx) - 1 : null,
            lyrics_slide_index: scLyricsIdx ? parseInt(scLyricsIdx) - 1 : null,
            verses: state.scriptureVerses,
            ref: state.scriptureRef,
            book_name: state.scriptureBookName,
            chapter: state.scriptureChapter,
            verse_start: state.scriptureVerseStart,
            verse_end: state.scriptureVerseEnd,
            skip: false,
          }
        : null,
      extra_verses: state.extraVerses.map((ev) => ({
        slide_index: ev.slide_index,
        book_name: ev.book_name,
        chapter: ev.chapter,
        verses: ev.verses,
      })),
    };

    formData.append("payload", JSON.stringify(payload));
    const res = await apiFetch("/api/generate", {
      method: "POST",
      body: formData,
    });

    if (res.headers.get("content-type")?.includes("json")) {
      const err = await res.json();
      showAlert("generate-alert", "❌ " + err.error, "error");
      return;
    }
    if (!res.ok) {
      showAlert("generate-alert", "❌ HTTP " + res.status, "error");
      return;
    }

    const blob = await res.blob();
    const cd = res.headers.get("Content-Disposition") || "";
    const m = cd.match(/filename[^;=\n]*=['"]?([^'"\n]+)['"]?/);
    const filename = m ? m[1] : "generated_presentation.pptx";

    downloadBlob(blob, filename);
    showAlert("generate-alert", "✓ PPT가 생성되었어요!", "success");
  } catch (e) {
    showAlert("generate-alert", "❌ 오류: " + e.message, "error");
  } finally {
    $("gen-loading").style.display = "none";
  }
}

// 설정(Config) 탭 찬송가 슬롯 관리
let cfgSlotEditMode = false;

const escapeAttr = (v) => String(v).replace(/&/g, "&amp;").replace(/"/g, "&quot;");

// 기본 슬롯을 "슬라이드 N 이후" 번호 순으로 정렬 (같은 번호는 기존 순서 유지)
function sortCfgSlots() {
  const slots = state.config.hymn_slots;
  if (slots) slots.sort((a, b) => a.after_slide_index - b.after_slide_index);
}

function renderCfgSlots() {
  // 번호를 입력하는 중에는 줄이 움직이지 않게 두고, 수정 완료/추가/저장 때 정렬한다
  if (!cfgSlotEditMode) sortCfgSlots();
  const list = $("cfg-slot-list");
  list.innerHTML = "";
  let cfgSlots = state.config.hymn_slots || [];
  const editBtn = $("cfg-slot-edit-btn");
  if (editBtn) editBtn.textContent = cfgSlotEditMode ? "✓ 수정 완료" : "✏️ 수정";

  cfgSlots.forEach((slot, idx) => {
    const div = document.createElement("div");
    div.className =
      "flex flex-wrap items-center gap-2.5 rounded-md border border-line bg-surface px-3.5 py-2.5";
    const skip = `<label class="skip-toggle"><input type="checkbox" ${
      slot.default_skip ? "checked" : ""
    } onchange="toggleCfgSlotDefaultSkip(${idx})"> 기본 스킵</label>`;
    const del = `<button class="btn btn-danger" onclick="removeCfgSlot(${idx})">✕</button>`;

    if (cfgSlotEditMode) {
      div.innerHTML = `
        <input type="text" value="${escapeAttr(slot.name)}" placeholder="슬롯 이름"
          class="min-w-0 flex-1" oninput="updateCfgSlot(${idx}, 'name', this.value)">
        <span class="whitespace-nowrap text-xs text-muted">슬라이드</span>
        <input type="number" min="1" value="${slot.after_slide_index + 1}"
          class="!w-20" oninput="updateCfgSlot(${idx}, 'after', this.value)">
        <span class="whitespace-nowrap text-xs text-muted">이후</span>
        ${skip}${del}
      `;
    } else {
      div.innerHTML = `
        <span class="min-w-[90px] flex-1 text-[13px] font-semibold text-ink">${slot.name}</span>
        <span class="text-xs text-muted">슬라이드 ${
          slot.after_slide_index + 1
        } 이후</span>
        ${skip}${del}
      `;
    }
    list.appendChild(div);
  });
  if (state.genSlots.length === 0 && cfgSlots.length > 0) {
    state.genSlots = cfgSlots.map(createGenSlot);
    renderSlots();
  }
}

// 수정 모드 전환: 슬롯 이름 / 몇 번째 슬라이드 이후인지 편집
function toggleCfgSlotEdit() {
  cfgSlotEditMode = !cfgSlotEditMode;
  renderCfgSlots();
}

// 수정 모드 입력값을 설정에 반영 (재렌더하지 않아 입력 중 포커스가 유지됨)
function updateCfgSlot(idx, field, value) {
  const slot = state.config.hymn_slots[idx];
  if (field === "name") {
    slot.name = value;
  } else {
    const n = parseInt(value);
    if (n >= 1) slot.after_slide_index = n - 1;
  }
}

function addCfgSlot() {
  const name = $("cfg-new-slot-name").value.trim();
  const after = $("cfg-new-slot-after").value;
  if (!name || !after) {
    alert("이름과 슬라이드 번호를 입력해주세요");
    return;
  }
  if (!state.config.hymn_slots) state.config.hymn_slots = [];
  state.config.hymn_slots.push({
    name,
    after_slide_index: parseInt(after) - 1,
  });
  sortCfgSlots();
  $("cfg-new-slot-name").value = "";
  $("cfg-new-slot-after").value = "";
  renderCfgSlots();
}

function toggleCfgSlotDefaultSkip(idx) {
  const slot = state.config.hymn_slots[idx];
  slot.default_skip = !slot.default_skip;
}

function removeCfgSlot(idx) {
  state.config.hymn_slots.splice(idx, 1);
  renderCfgSlots();
}

function saveConfig() {
  // 성가대/성경구절/추가구절 슬라이드 번호 기본값 캐싱
  const readIdx = (id) => {
    const v = $(id)?.value;
    return v ? parseInt(v) : null;
  };
  state.config.slide_defaults = {
    choir_title_idx: readIdx("choir-title-idx"),
    choir_lyrics_idx: readIdx("choir-lyrics-idx"),
    scripture_title_idx: readIdx("sc-title-idx"),
    scripture_lyrics_idx: readIdx("sc-lyrics-idx"),
    extra_verse_slide_idx: readIdx("ev-slide-idx"),
  };

  sortCfgSlots();
  if (!writeCachedConfig(state.config)) {
    showAlert("cfg-alert", "❌ 이 브라우저에서는 설정을 저장할 수 없어요", "error");
    return;
  }

  sortCfgSlots();
  state.genSlots = state.config.hymn_slots.map(createGenSlot);
  renderSlots();
  renderCfgSlots();
  showAlert("cfg-alert", "✓ 설정이 저장되었어요!", "success");
}

// 공통 다운로드 헬퍼
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

// UI Alert 알림창 컴포넌트 헬퍼
function showAlert(id, msg, type) {
  const el = $(id);
  if (!el) return;
  el.innerHTML = `<div class="alert alert-${type}">${msg}</div>`;
  setTimeout(() => {
    el.innerHTML = "";
  }, 5000);
}

// 텍스트 상태 한 줄 알림창 헬퍼
function showAlertMessage(elementId, text, color) {
  const element = $(elementId);
  if (!element) return;
  element.textContent = text;
  element.style.color = color;
}
