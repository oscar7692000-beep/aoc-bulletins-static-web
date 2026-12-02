// 法務部矯正署彰化監獄 — 戒護業務查詢系統第二版（純靜態網頁免 Python 版）
const ALL_BULLETINS = Array.isArray(window.STATIC_BULLETINS) ? window.STATIC_BULLETINS : [];
const STATIC_CHAPTERS = Array.isArray(window.STATIC_CHAPTERS) ? window.STATIC_CHAPTERS : [];
const GROUP_ORDER = ["安全督導組", "綜合規劃組", "教化輔導組", "後勤資源組", "矯正醫療組"];
const EXACT_GROUPS = new Set(GROUP_ORDER);

const state = {
  group: "全部",
  chapter: "all",
  year: "全部",
  q: "",
  word: "",
  page: 1,
  pageSize: 24,
  total: 0,
  filteredAll: [],
  items: [],
  currentDetail: null,
  selectedMap: new Map(),
};

function formatRocDateTime(date = new Date()) {
  const rocYear = date.getFullYear() - 1911;
  const month = date.getMonth() + 1;
  const day = date.getDate();
  const hh = String(date.getHours()).padStart(2, "0");
  const mm = String(date.getMinutes()).padStart(2, "0");
  const ss = String(date.getSeconds()).padStart(2, "0");
  return `民國 ${rocYear}年${month}月${day}日 ${hh}時${mm}分${ss}秒`;
}

function startRocClock() {
  const el = document.getElementById("rocClock");
  if (!el) return;
  const pad = (n) => String(n).padStart(2, "0");
  const tick = () => {
    const now = new Date();
    const dateStr = `${now.getFullYear()}/${pad(now.getMonth() + 1)}/${pad(now.getDate())}`;
    const timeStr = `${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
    el.innerHTML = `<span class="clock-date">${dateStr}</span><span class="clock-time">${timeStr}</span>`;
  };
  tick();
  setInterval(tick, 1000);
}

const STOP_WORDS = new Set([
  "之", "於", "為", "本", "各", "依", "及", "與", "或", "並", "以", "由", "其", "該", "等",
  "如", "有", "無", "不", "得", "應", "須", "可", "能", "已", "將", "再", "仍", "均", "皆",
  "即", "則", "若", "但", "而", "且", "因", "故", "所", "者", "中", "內", "外", "上", "下",
  "前", "後", "間", "時", "日", "月", "年", "分", "第", "項", "款", "條", "號", "頁", "共",
  "辦理", "事項", "相關", "規定", "如下", "如說明", "機關", "各機關", "矯正機關", "各矯正機關",
  "本署", "法務部", "矯正署", "所屬", "所屬機關", "函示", "函頒", "函送", "函報", "計達", "諒達",
  "重申", "提示", "請各", "請確", "確實", "落實", "加強", "強化", "提升", "確保", "避免", "防止",
  "進行", "執行", "實施", "作業", "情形", "方式", "原則", "參考", "使用", "人員", "工作", "業務",
  "部分", "邇來", "近來", "近日", "近期", "發現", "發生", "事件", "案件", "處理", "處置", "檢視",
  "宣達", "宣導", "配合", "注意", "妥適", "即時", "立即", "定期", "不定期", "隨時", "每月", "每年",
  "年度", "本年度", "今年", "明年度", "相關規定", "有關", "關於", "依據", "參照", "前揭", "上開",
  "開揭", "旨揭", "是類", "類此", "情事", "俾利", "俾免", "以維", "以符", "以資", "以免",
  "切勿", "勿再", "不得", "不可", "無法", "沒有", "是否", "如何", "以上", "以下", "之一", "其中",
  "同時", "此外", "另外", "以及", "並且", "或者", "但是", "因此", "所以", "可以", "應該", "必須",
  "需要", "一般", "重要", "主要", "必要", "適當", "各項", "各該", "各級", "各科", "各組", "各類",
  "陳報", "報署", "備查", "核定", "核銷", "填報", "登載", "登錄", "檢附", "檢送", "傳送", "送交",
  "公文", "函文", "電子", "系統", "資料", "文件", "表件", "紀錄", "名冊", "清冊", "計畫", "要點",
  "辦法", "條例", "規範", "標準", "程序", "機制", "措施", "項目", "內容", "日期", "時間", "期限",
  "承辦", "承辦人", "主管", "同仁", "機關首長", "首長", "單位", "網站", "網路", "郵件", "信箱",
  "電話", "傳真", "通知", "聯繫", "聯絡", "協助", "督導", "考核", "評比", "查核", "稽核", "檢核",
  "http", "https", "www", "gov", "tw", "moj", "mail", "com",
  "安全督導組", "綜合規劃組", "教化輔導組", "後勤資源組", "矯正醫療組",
]);

const $ = (id) => document.getElementById(id);

function showToast(msg) {
  const el = $("toast");
  el.textContent = msg;
  el.classList.remove("hidden");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.classList.add("hidden"), 2800);
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function highlightText(text) {
  let html = escapeHtml(text);
  const terms = [];
  if (state.word) terms.push(state.word);
  if (state.q.trim()) {
    state.q.trim().split(/\s+/).forEach((t) => { if (t) terms.push(t); });
  }
  const unique = Array.from(new Set(terms)).sort((a, b) => b.length - a.length);
  for (const term of unique) {
    const safe = term.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    html = html.replace(new RegExp(safe, "gi"), (m) => `<mark>${m}</mark>`);
  }
  return html;
}

function groupBadgeClass(g) {
  const known = ["安全督導組", "後勤資源組", "教化輔導組", "矯正醫療組", "綜合規劃組"];
  return known.includes(g) ? `badge-g-${g}` : "badge-g-default";
}

function toChineseNum(n) {
  const digits = "零一二三四五六七八九";
  if (n <= 0) return String(n);
  if (n < 10) return digits[n];
  if (n < 20) return "十" + (n === 10 ? "" : digits[n % 10]);
  if (n < 100) {
    const t = Math.floor(n / 10);
    const u = n % 10;
    return digits[t] + "十" + (u === 0 ? "" : digits[u]);
  }
  return String(n);
}

// ---------- Stats & Filters ----------

function initStatsAndTabs() {
  const total = ALL_BULLETINS.length;
  const withDoc = ALL_BULLETINS.filter((x) => (x.doc_numbers || "").trim().length > 0).length;
  $("statTotal").textContent = total.toLocaleString();
  $("statWithDoc").textContent = withDoc.toLocaleString();

  const groupMap = new Map();
  const yearMap = new Map();
  for (const it of ALL_BULLETINS) {
    groupMap.set(it.group_name, (groupMap.get(it.group_name) || 0) + 1);
    if (it.roc_year > 0) yearMap.set(it.roc_year, (yearMap.get(it.roc_year) || 0) + 1);
  }
  const groups = Array.from(groupMap.entries()).sort((a, b) => {
    const ia = GROUP_ORDER.indexOf(a[0]);
    const ib = GROUP_ORDER.indexOf(b[0]);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return b[1] - a[1];
  });
  const years = Array.from(yearMap.entries()).sort((a, b) => b[0] - a[0]);

  const tabsEl = $("groupTabs");
  tabsEl.innerHTML = [
    `<button type="button" class="group-tab ${state.group === "全部" ? "active" : ""}" data-group="全部">全部各組<span class="tab-cnt">${total.toLocaleString()}</span></button>`,
    ...groups.map(
      ([g, cnt]) =>
        `<button type="button" class="group-tab ${state.group === g ? "active" : ""}" data-group="${escapeHtml(g)}">${escapeHtml(g)}<span class="tab-cnt">${cnt.toLocaleString()}</span></button>`
    ),
  ].join("");

  const chNav = $("chapterNav");
  if (chNav && STATIC_CHAPTERS.length) {
    const chMap = new Map();
    for (const it of ALL_BULLETINS) {
      chMap.set(it.chapter_id || "ch01", (chMap.get(it.chapter_id || "ch01") || 0) + 1);
    }
    chNav.innerHTML = STATIC_CHAPTERS.map((c) => {
      const cnt = c.id === "all" ? total : (chMap.get(c.id) || 0);
      return `<button type="button" class="chapter-btn ${state.chapter === c.id ? "active" : ""}" data-chapter="${escapeHtml(c.id)}"><span class="chapter-left"><span>${escapeHtml(c.icon || "📌")}</span><span>${escapeHtml(c.name)}</span></span><span class="chapter-cnt">${cnt}</span></button>`;
    }).join("");
  }

  const yearSel = $("yearSelect");
  yearSel.innerHTML = `<option value="全部">全部年份（100年起）</option>`;
  for (const [y, cnt] of years) {
    const opt = document.createElement("option");
    opt.value = String(y);
    opt.textContent = `民國 ${y} 年（${cnt} 點）`;
    yearSel.appendChild(opt);
  }
}

$("groupTabs").addEventListener("click", (e) => {
  const btn = e.target.closest(".group-tab");
  if (!btn) return;
  state.group = btn.dataset.group;
  state.page = 1;
  document.querySelectorAll(".group-tab").forEach((b) => b.classList.toggle("active", b.dataset.group === state.group));
  refreshAll();
});

$("yearSelect").addEventListener("change", (e) => {
  state.year = e.target.value;
  state.page = 1;
  refreshAll();
});

let searchTimer = null;
$("searchInput").addEventListener("input", (e) => {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(() => {
    state.q = e.target.value;
    state.page = 1;
    refreshAll();
  }, 180);
});

const chapterNavEl = $("chapterNav");
if (chapterNavEl) {
  chapterNavEl.addEventListener("click", (e) => {
    const btn = e.target.closest(".chapter-btn");
    if (!btn) return;
    state.chapter = btn.dataset.chapter || "all";
    state.page = 1;
    chapterNavEl.querySelectorAll(".chapter-btn").forEach((b) => b.classList.toggle("active", b.dataset.chapter === state.chapter));
    refreshAll();
  });
}

$("clearFiltersBtn").addEventListener("click", () => {
  state.group = "全部";
  state.chapter = "all";
  state.year = "全部";
  state.q = "";
  state.word = "";
  state.page = 1;
  $("searchInput").value = "";
  $("yearSelect").value = "全部";
  document.querySelectorAll(".group-tab").forEach((b) => b.classList.toggle("active", b.dataset.group === "全部"));
  if (chapterNavEl) chapterNavEl.querySelectorAll(".chapter-btn").forEach((b) => b.classList.toggle("active", b.dataset.chapter === "all"));
  refreshAll();
});

function filterRecords(includeWord = true) {
  const rawTokens = state.q.trim() ? state.q.trim().split(/\s+/).filter(Boolean) : [];
  const wordLower = includeWord && state.word ? state.word.toLowerCase() : "";

  return ALL_BULLETINS.filter((it) => {
    if (state.group !== "全部" && it.group_name !== state.group) return false;
    if (state.chapter !== "all" && (it.chapter_id || "ch01") !== state.chapter) return false;
    if (state.year !== "全部" && String(it.roc_year) !== state.year) return false;
    if (rawTokens.length) {
      const hay = `${it.title}\n${it.content}\n${it.doc_numbers}\n${it.tags}\n${it.period_label}\n${it.group_name}\n${it.ocr_text || ""}`.toLowerCase();
      for (const rt of rawTokens) {
        if (EXACT_GROUPS.has(rt)) {
          if (it.group_name !== rt) return false;
        } else if (!hay.includes(rt.toLowerCase())) {
          return false;
        }
      }
    }
    if (wordLower) {
      const hayW = `${it.title}\n${it.content}\n${it.tags}`.toLowerCase();
      if (!hayW.includes(wordLower)) return false;
    }
    return true;
  });
}

// ---------- Word Cloud ----------

const segmenter = typeof Intl !== "undefined" && Intl.Segmenter
  ? new Intl.Segmenter("zh-Hant", { granularity: "word" })
  : null;

function buildWordCloud() {
  const corpusItems = filterRecords(false);
  const canvas = $("wordCloudCanvas");
  const freq = new Map();

  for (const row of corpusItems) {
    const text = `${row.title || ""} ${(row.tags || "").replace(/[,、]/g, " ")} ${(row.content || "").slice(0, 260)}`;
    if (segmenter) {
      for (const seg of segmenter.segment(text)) {
        if (!seg.isWordLike) continue;
        const w = seg.segment.trim();
        if (w.length < 2 || w.length > 6) continue;
        if (/^\d+$/.test(w) || STOP_WORDS.has(w) || /^[a-z0-9]+$/i.test(w)) continue;
        if (!/[\u4e00-\u9fff]/.test(w)) continue;
        freq.set(w, (freq.get(w) || 0) + 1);
      }
    } else {
      const chunks = text.match(/[\u4e00-\u9fff]{2,4}/g) || [];
      for (const w of chunks) {
        if (!STOP_WORDS.has(w)) freq.set(w, (freq.get(w) || 0) + 1);
      }
    }
  }

  const topWords = Array.from(freq.entries())
    .filter(([, cnt]) => cnt >= 2)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 48);

  if (!topWords.length) {
    canvas.innerHTML = `<span class="muted">目前篩選範圍尚無足夠詞頻資料</span>`;
    return;
  }

  const maxCnt = topWords[0][1];
  const minCnt = topWords[topWords.length - 1][1];
  const colors = ["#1e3a5f", "#0369a1", "#0f766e", "#b45309", "#6d28d9", "#9f1239", "#334155"];

  const visual = topWords.map(([w, cnt], idx) => {
    const ratio = maxCnt === minCnt ? 1 : (cnt - minCnt) / (maxCnt - minCnt);
    return { w, cnt, size: (12.5 + ratio * 15).toFixed(1), color: colors[idx % colors.length] };
  });
  visual.sort((a, b) => a.w.localeCompare(b.w, "zh-Hant"));

  canvas.innerHTML = visual
    .map(
      (v) => `
      <button type="button" class="cloud-word ${state.word === v.w ? "active" : ""}" data-word="${escapeHtml(v.w)}" style="font-size:${v.size}px;color:${state.word === v.w ? "#fff" : v.color}" title="出現約 ${v.cnt} 次，點擊篩選">
        ${escapeHtml(v.w)}<span class="wc-num">${v.cnt}</span>
      </button>`
    )
    .join("");

  const scopeDesc = [state.group !== "全部" ? state.group : "全部各組", state.year !== "全部" ? `民國 ${state.year} 年` : "全年份"].join("・");
  $("cloudHint").textContent = `${scopeDesc} 高頻重點詞（共分析 ${corpusItems.length.toLocaleString()} 點，點擊詞彙即可篩選）`;
}

$("wordCloudCanvas").addEventListener("click", (e) => {
  const btn = e.target.closest(".cloud-word");
  if (!btn) return;
  const w = btn.dataset.word;
  state.word = state.word === w ? "" : w;
  state.page = 1;
  refreshListAndBadges();
  buildWordCloud();
});

$("toggleCloudBtn").addEventListener("click", () => {
  const body = $("wordCloudBody");
  const collapsed = body.classList.toggle("hidden");
  $("toggleCloudBtn").textContent = collapsed ? "展開文字雲" : "收合";
});

// ---------- List & Pagination ----------

function renderActiveFilters() {
  const bar = $("activeFilterBar");
  const chips = [];
  if (state.group !== "全部") chips.push(`組別：${state.group}`);
  if (state.year !== "全部") chips.push(`年份：民國 ${state.year} 年`);
  if (state.word) chips.push(`文字雲：${state.word}`);
  if (state.q.trim()) chips.push(`關鍵字：${state.q.trim()}`);

  const hasFilter = chips.length > 0;
  $("clearFiltersBtn").classList.toggle("hidden", !hasFilter);
  bar.classList.toggle("hidden", !hasFilter);
  if (hasFilter) {
    bar.innerHTML = chips.map((c) => `<span class="filter-chip">${escapeHtml(c)}</span>`).join("");
  }
}

function getAttachmentsList(it) {
  if (it && Array.isArray(it.attachments) && it.attachments.length) return it.attachments;
  if (it && it.attachment_path) {
    return [{ id: "att_legacy", name: it.attachment_name || it.attachment_path, path: it.attachment_path, ocr_text: it.ocr_text || "" }];
  }
  return [];
}

function renderList() {
  const listEl = $("resultList");
  if (!state.items.length) {
    listEl.innerHTML = `<div class="empty-state">查無符合條件的宣達事項，請嘗試更換關鍵字或點擊「清除篩選」。</div>`;
    updateSelectionUI();
    return;
  }

  listEl.innerHTML = state.items
    .map((it) => {
      const checked = state.selectedMap.has(String(it.id));
      const atts = getAttachmentsList(it);
      return `
        <article class="item-card ${checked ? "selected" : ""}" data-id="${it.id}">
          <div class="card-top">
            <div class="card-top-left">
              <input type="checkbox" class="card-check" data-check-id="${it.id}" ${checked ? "checked" : ""} aria-label="勾選此點以供列印" />
              <span class="badge ${groupBadgeClass(it.group_name)}">${escapeHtml(it.group_name)}</span>
            </div>
            <span class="badge-period">${escapeHtml(it.period_label || `${it.roc_year}年${it.roc_month}月`)}・${escapeHtml(it.item_no || "")}</span>
          </div>
          <h3 class="item-title">${highlightText(it.title)}</h3>
          <p class="item-snippet">${highlightText(it.content.slice(0, 180))}</p>
          ${it.doc_numbers ? `<div class="item-docnums">📌 ${highlightText(it.doc_numbers)}</div>` : ""}
          ${atts.length ? `<div class="item-docnums" style="color:#0369a1;margin-top:4px;">📎 已附 ${atts.length} 份公文：${escapeHtml(atts.map((a) => a.name).join("、"))}</div>` : ""}
        </article>
      `;
    })
    .join("");
  updateSelectionUI();
}

function updateSelectionUI() {
  const cnt = state.selectedMap.size;
  $("selectedCount").textContent = String(cnt);
  $("printSelectedBtn").disabled = cnt === 0;
  $("exportSelectedCsvBtn").disabled = cnt === 0;
  $("clearSelectedBtn").classList.toggle("hidden", cnt === 0);
  $("exportFilteredCount").textContent = state.total.toLocaleString();
}

function renderPagination() {
  const bar = $("paginationBar");
  const totalPages = Math.max(1, Math.ceil(state.total / state.pageSize));
  if (totalPages <= 1) {
    bar.classList.add("hidden");
    return;
  }
  bar.classList.remove("hidden");
  $("pageInfo").textContent = `第 ${state.page} / ${totalPages} 頁（共 ${state.total.toLocaleString()} 點）`;
  $("prevPageBtn").disabled = state.page <= 1;
  $("nextPageBtn").disabled = state.page >= totalPages;
}

function refreshListAndBadges() {
  state.filteredAll = filterRecords(true);
  state.total = state.filteredAll.length;
  const start = (state.page - 1) * state.pageSize;
  state.items = state.filteredAll.slice(start, start + state.pageSize);
  $("statFiltered").textContent = state.total.toLocaleString();
  renderActiveFilters();
  renderList();
  renderPagination();
}

function refreshAll() {
  refreshListAndBadges();
  buildWordCloud();
}

$("prevPageBtn").addEventListener("click", () => {
  if (state.page > 1) { state.page--; refreshListAndBadges(); window.scrollTo({ top: 0, behavior: "smooth" }); }
});
$("nextPageBtn").addEventListener("click", () => {
  const totalPages = Math.ceil(state.total / state.pageSize);
  if (state.page < totalPages) { state.page++; refreshListAndBadges(); window.scrollTo({ top: 0, behavior: "smooth" }); }
});

$("resultList").addEventListener("click", (e) => {
  const chk = e.target.closest(".card-check");
  if (chk) {
    e.stopPropagation();
    const id = String(chk.dataset.checkId);
    const item = state.items.find((x) => String(x.id) === id);
    const card = chk.closest(".item-card");
    if (chk.checked && item) {
      state.selectedMap.set(id, item);
      card?.classList.add("selected");
    } else {
      state.selectedMap.delete(id);
      card?.classList.remove("selected");
    }
    updateSelectionUI();
    return;
  }
  const card = e.target.closest(".item-card");
  if (!card) return;
  const item = state.items.find((x) => String(x.id) === card.dataset.id);
  if (item) openDetailModal(item);
});

$("selectPageBtn").addEventListener("click", () => {
  for (const it of state.items) state.selectedMap.set(String(it.id), it);
  renderList();
});
$("clearSelectedBtn").addEventListener("click", () => {
  state.selectedMap.clear();
  renderList();
});

// ---------- Print Helpers ----------

let cachedLogoDataUrl = "";
function getPrintLogoSrc() {
  if (cachedLogoDataUrl) return cachedLogoDataUrl;
  const brandImg = document.querySelector(".brand-logo");
  if (brandImg && brandImg.complete && brandImg.naturalWidth > 0) {
    try {
      const canvas = document.createElement("canvas");
      canvas.width = brandImg.naturalWidth;
      canvas.height = brandImg.naturalHeight;
      canvas.getContext("2d").drawImage(brandImg, 0, 0);
      cachedLogoDataUrl = canvas.toDataURL("image/png");
      return cachedLogoDataUrl;
    } catch {}
  }
  return "./logo-aoc.png";
}

async function triggerPrintWithImages() {
  const imgs = Array.from($("printArea").querySelectorAll("img"));
  await Promise.all(
    imgs.map((img) => {
      if (img.complete && img.naturalWidth > 0) {
        return typeof img.decode === "function" ? img.decode().catch(() => {}) : Promise.resolve();
      }
      return new Promise((resolve) => { img.onload = resolve; img.onerror = resolve; setTimeout(resolve, 1500); });
    })
  );
  requestAnimationFrame(() => window.print());
}

function printBulletins(itemsToPrint) {
  if (!itemsToPrint || !itemsToPrint.length) {
    showToast("請先勾選至少一點宣達事項");
    return;
  }
  const sortedItems = itemsToPrint.slice().sort((a, b) => {
    const ga = GROUP_ORDER.indexOf(a.group_name);
    const gb = GROUP_ORDER.indexOf(b.group_name);
    const ra = ga === -1 ? 99 : ga;
    const rb = gb === -1 ? 99 : gb;
    if (ra !== rb) return ra - rb;
    if ((b.roc_year || 0) !== (a.roc_year || 0)) return (b.roc_year || 0) - (a.roc_year || 0);
    if ((b.roc_month || 0) !== (a.roc_month || 0)) return (b.roc_month || 0) - (a.roc_month || 0);
    return (a.id || 0) - (b.id || 0);
  });
  const nowStr = formatRocDateTime(new Date());
  $("printArea").innerHTML = `
    <div class="print-header">
      <div class="print-header-brand">
        <img src="${getPrintLogoSrc()}" alt="法務部矯正署徽章" />
        <div>
          <div class="print-header-sub">法務部矯正署彰化監獄</div>
          <div class="print-header-title">矯正署各組宣達事項列印清冊</div>
        </div>
      </div>
      <div class="print-meta">
        <div>列印時間：${escapeHtml(nowStr)}</div>
        <div>共計列印：${sortedItems.length} 點</div>
      </div>
    </div>
    ${sortedItems
      .map(
        (it, idx) => `
          <div class="print-item">
            <div class="print-item-head">
              <span>${toChineseNum(idx + 1)}、【${escapeHtml(it.group_name)}】${escapeHtml(it.title)}</span>
              <span>${escapeHtml(it.period_label || `${it.roc_year}年${it.roc_month}月`)} ${escapeHtml(it.item_no || "")}</span>
            </div>
            ${it.doc_numbers ? `<div class="print-item-docnums">引用公文字號：${escapeHtml(it.doc_numbers)}</div>` : ""}
            <div class="print-item-content">${escapeHtml(it.content)}</div>
          </div>`
      )
      .join("")}
  `;
  triggerPrintWithImages();
}

$("printSelectedBtn").addEventListener("click", () => printBulletins(Array.from(state.selectedMap.values())));
$("detailPrintBtn").addEventListener("click", () => { if (state.currentDetail) printBulletins([state.currentDetail]); });

// ---------- Detail & Compare Modals ----------

function openDetailModal(it) {
  state.currentDetail = it;
  const atts = getAttachmentsList(it);
  $("detailMetaTop").innerHTML = `
    <span class="badge ${groupBadgeClass(it.group_name)}">${escapeHtml(it.group_name)}</span>
    <span class="badge-period">${escapeHtml(it.period_label || `${it.roc_year}年${it.roc_month}月`)} ${escapeHtml(it.item_no || "")}</span>
  `;
  $("detailTitle").textContent = it.title;
  $("detailBody").innerHTML = `
    ${it.doc_numbers ? `<div class="detail-section"><h3>引用公文字號</h3><p>${highlightText(it.doc_numbers)}</p></div>` : ""}
    ${it.tags ? `<div class="detail-section"><h3>標籤</h3><p>${escapeHtml(it.tags)}</p></div>` : ""}
    ${
      atts.length
        ? `<div class="detail-section">
            <h3>已掛載公文原檔（共 ${atts.length} 份）</h3>
            <ul class="detail-att-list">
              ${atts
                .map(
                  (a, idx) => `
                  <li class="detail-att-item">
                    <span>📄 ${escapeHtml(a.name)}</span>
                    <button type="button" class="btn btn-sm btn-secondary" data-open-att-idx="${idx}">🔍 開啟比對</button>
                  </li>`
                )
                .join("")}
            </ul>
          </div>`
        : ""
    }
    <div class="detail-section">
      <h3>完整宣達內容</h3>
      <div class="detail-content-box">${highlightText(it.content)}</div>
    </div>
    <div class="muted">來源：${escapeHtml(it.source_file || "彙整表")}</div>
  `;
  $("detailCompareBtn").classList.toggle("hidden", atts.length === 0);
  $("detailModal").classList.remove("hidden");
}

let currentCompareAttIdx = 0;

function renderCompareAttachment(it, idx = 0) {
  const atts = getAttachmentsList(it);
  if (!atts.length) return;
  currentCompareAttIdx = Math.max(0, Math.min(idx, atts.length - 1));
  const att = atts[currentCompareAttIdx];

  const tabsEl = $("compareAttTabs");
  if (atts.length > 1) {
    tabsEl.classList.remove("hidden");
    tabsEl.innerHTML = atts
      .map(
        (a, i) => `
        <button type="button" class="compare-att-tab ${i === currentCompareAttIdx ? "active" : ""}" data-cmp-idx="${i}">
          📄 附件${toChineseNum(i + 1)}：${escapeHtml(a.name)}
        </button>`
      )
      .join("");
  } else {
    tabsEl.classList.add("hidden");
    tabsEl.innerHTML = "";
  }

  const fileUrl = `./attachments/${encodeURIComponent(att.path)}`;
  const ext = (att.name || att.path).split(".").pop().toLowerCase();

  $("compareOpenNewTab").href = fileUrl;
  $("compareFileInfo").textContent = `公文原檔（${currentCompareAttIdx + 1}/${atts.length}）：${att.name || att.path}`;
  const ocrStr = att.ocr_text || it.ocr_text || "";
  $("compareOcrText").innerHTML = ocrStr ? highlightText(ocrStr) : "（無 OCR 文字內容）";

  const preview = $("comparePreviewArea");
  if (ext === "pdf") {
    preview.innerHTML = `<iframe src="${fileUrl}" title="公文 PDF 預覽"></iframe>`;
  } else if (["png", "jpg", "jpeg", "bmp", "tif", "tiff"].includes(ext)) {
    preview.innerHTML = `<img src="${fileUrl}" alt="公文掃描影像" />`;
  } else {
    preview.innerHTML = `<div style="padding:24px;text-align:center;color:#475569;">📄 Word 公文檔（<strong>${escapeHtml(att.name)}</strong>）<br/><a href="${fileUrl}" target="_blank" class="btn btn-sm btn-secondary" style="margin-top:10px;display:inline-block;">另開原檔</a></div>`;
  }
}

function openCompareModal(it, idx = 0) {
  const atts = getAttachmentsList(it);
  if (!atts.length) return;
  $("compareLeftMeta").textContent = `${it.group_name}｜${it.period_label || `${it.roc_year}年${it.roc_month}月`} ${it.item_no || ""}`;
  $("compareLeftTitle").textContent = it.title;
  $("compareLeftDocs").textContent = it.doc_numbers ? `📌 ${it.doc_numbers}` : "";
  $("compareLeftContent").innerHTML = highlightText(it.content);
  renderCompareAttachment(it, idx);
  $("compareModal").classList.remove("hidden");
}

$("compareAttTabs").addEventListener("click", (e) => {
  const btn = e.target.closest("button[data-cmp-idx]");
  if (btn && state.currentDetail) renderCompareAttachment(state.currentDetail, Number(btn.dataset.cmpIdx));
});
$("detailBody").addEventListener("click", (e) => {
  const btn = e.target.closest("button[data-open-att-idx]");
  if (btn && state.currentDetail) openCompareModal(state.currentDetail, Number(btn.dataset.openAttIdx));
});
$("detailCompareBtn").addEventListener("click", () => { if (state.currentDetail) openCompareModal(state.currentDetail, 0); });

$("comparePrintBtn").addEventListener("click", () => {
  const it = state.currentDetail;
  if (!it) return;
  const atts = getAttachmentsList(it);
  const att = atts[currentCompareAttIdx] || atts[0] || {};
  const nowStr = formatRocDateTime(new Date());
  const ext = (att.name || att.path || "").split(".").pop().toLowerCase();
  const isImg = ["png", "jpg", "jpeg", "bmp", "tif", "tiff"].includes(ext);
  const fileUrl = att.path ? `./attachments/${encodeURIComponent(att.path)}` : "";
  const ocrContent = att.ocr_text || it.ocr_text || "（無 OCR 文字內容）";

  $("printArea").innerHTML = `
    <div class="print-header">
      <div class="print-header-brand">
        <img src="${getPrintLogoSrc()}" alt="法務部矯正署徽章" />
        <div>
          <div class="print-header-sub">法務部矯正署彰化監獄</div>
          <div class="print-header-title">宣達事項與原始公文互相比對表</div>
        </div>
      </div>
      <div class="print-meta">
        <div>列印時間：${escapeHtml(nowStr)}</div>
        <div>公文附件：${escapeHtml(att.name || "無")}</div>
      </div>
    </div>
    <div class="print-compare-grid">
      <div class="print-compare-col">
        <h4>一、資料庫宣達事項（${escapeHtml(it.group_name)}）</h4>
        <div style="font-weight:700;margin-bottom:6px;">${escapeHtml(it.title)}</div>
        <div style="font-size:10pt;color:#1e3a5f;margin-bottom:6px;">出處：${escapeHtml(it.period_label || "")} ${escapeHtml(it.item_no || "")}</div>
        ${it.doc_numbers ? `<div style="font-size:10pt;color:#1e3a5f;margin-bottom:6px;">引用文號：${escapeHtml(it.doc_numbers)}</div>` : ""}
        <div class="print-item-content">${escapeHtml(it.content)}</div>
      </div>
      <div class="print-compare-col">
        <h4>二、原始公文／OCR 辨識內容（${escapeHtml(att.name || "")}）</h4>
        ${isImg && fileUrl ? `<img src="${fileUrl}" class="print-compare-img" alt="公文影像" />` : ""}
        <div class="print-item-content">${escapeHtml(ocrContent)}</div>
      </div>
    </div>
  `;
  triggerPrintWithImages();
});

$("detailCopyBtn").addEventListener("click", async () => {
  const it = state.currentDetail;
  if (!it) return;
  const text = `【${it.group_name}｜${it.period_label}】\n${it.content}`;
  try { await navigator.clipboard.writeText(text); showToast("已複製宣達全文至剪貼簿"); }
  catch { showToast("無法自動複製，請手動選取文字"); }
});

// ---------- Client-side CSV Export ----------

function sanitizeCsvCell(v) {
  const s = v == null ? "" : String(v);
  return s && /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function csvEscape(v) {
  const s = String(v == null ? "" : v);
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

function exportRowsToCsv(rows, tagLabel) {
  const qKw = state.q.trim();
  const header = [
    "宣達出處", "組別", "民國年", "月份", "項次",
    "發文字號（公文系統查詢用）", "純數字文號（快查複製）", "全部引用文號",
    "標題摘要", "標籤", "完整宣達內容",
  ];
  const lines = [header.map(csvEscape).join(",")];
  for (const r of rows) {
    const pNorm = (r.period_label || `${r.roc_year}年${r.roc_month}月`).replace("月份", "月");
    const sourceLabel = `${pNorm}${r.group_name}${r.item_no || ""}`;
    const docList = (r.doc_numbers || "").split("、").map((x) => x.trim()).filter(Boolean);
    let primaryDoc = "";
    if (docList.length) {
      primaryDoc = (qKw && docList.find((d) => d.includes(qKw))) || docList[0];
    }
    const dm = primaryDoc.match(/(\d{5,14})/);
    const docDigits = dm ? `="${dm[1]}"` : "";

    const rowCells = [
      sanitizeCsvCell(sourceLabel),
      sanitizeCsvCell(r.group_name),
      r.roc_year,
      r.roc_month,
      sanitizeCsvCell(r.item_no),
      sanitizeCsvCell(primaryDoc),
      docDigits,
      sanitizeCsvCell(r.doc_numbers),
      sanitizeCsvCell(r.title),
      sanitizeCsvCell(r.tags),
      sanitizeCsvCell(r.content),
    ];
    lines.push(rowCells.map(csvEscape).join(","));
  }
  const blob = new Blob(["\ufeff" + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const today = new Date().toISOString().slice(0, 10).replace(/-/g, "");
  a.href = url;
  a.download = `矯正署宣達清冊_${tagLabel}_${rows.length}點_${today}.csv`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  showToast(`已匯出 ${rows.length} 點至 CSV 清冊`);
}

$("exportCsvBtn").addEventListener("click", () => exportRowsToCsv(state.filteredAll, state.q.trim() ? state.q.trim().slice(0, 12) : "查詢結果"));
$("exportFilteredCsvBtn").addEventListener("click", () => exportRowsToCsv(state.filteredAll, state.q.trim() ? state.q.trim().slice(0, 12) : "查詢結果"));
$("exportSelectedCsvBtn").addEventListener("click", () => {
  if (!state.selectedMap.size) { showToast("請先勾選要匯出的宣達事項"); return; }
  exportRowsToCsv(Array.from(state.selectedMap.values()), "已勾選");
});

// ---------- Modal Helpers ----------

function closeModal(id) { $(id).classList.add("hidden"); }

document.addEventListener("click", (e) => {
  const btn = e.target.closest("[data-close-modal]");
  if (btn) closeModal(btn.dataset.closeModal);
  if (e.target.classList.contains("modal-backdrop")) e.target.classList.add("hidden");
});

document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    closeModal("detailModal");
    closeModal("compareModal");
    closeModal("quizModal");
  }
});

// ---------- 105 題實務隨堂測驗 & 頒獎 ----------

const quizState = { mode: "mixed", count: 10, questions: [], currentIndex: 0, correctCount: 0, answered: false, records: [] };

function shuffleArray(arr) {
  const copy = [...arr];
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

function buildQuizQuestions(mode, count = 10) {
  const bank = Array.isArray(window.QUIZ_BANK) ? window.QUIZ_BANK : [];
  const secPool = shuffleArray(bank.filter((q) => q.group === "安全督導組"));
  const otherPool = shuffleArray(bank.filter((q) => q.group !== "安全督導組"));
  let picked = [];
  if (mode === "security_only") {
    picked = secPool.slice(0, count);
  } else {
    const secCount = Math.round(count * 0.7);
    picked = shuffleArray([...secPool.slice(0, secCount), ...otherPool.slice(0, count - secCount)]);
  }
  return picked.map((q) => {
    const tagged = q.options.map((text, idx) => ({ text, isAns: idx === q.answer }));
    const mixedOpts = shuffleArray(tagged);
    return { ...q, options: mixedOpts.map((o) => o.text), answer: mixedOpts.findIndex((o) => o.isAns) };
  });
}

function showQuizStartView() {
  const bankLen = Array.isArray(window.QUIZ_BANK) ? window.QUIZ_BANK.length : 0;
  const subEl = document.querySelector("#quizModal .modal-header .muted");
  if (subEl && bankLen > 0) {
    subEl.textContent = `精選自 ${bankLen} 題實務法令與戒護重點題庫（含宣達出處解析）`;
  }
  document.querySelectorAll(".quiz-mode-btn").forEach((b) => b.classList.toggle("active", b.dataset.quizMode === quizState.mode));
  $("quizStartView").classList.remove("hidden");
  $("quizPlayView").classList.add("hidden");
  $("quizResultView").classList.add("hidden");
  $("quizBackSetupBtn").classList.add("hidden");
  $("quizRestartBtn").classList.add("hidden");
  $("quizNextBtn").classList.add("hidden");
  $("quizScoreLive").textContent = "請選擇出題範圍與題數開始";
}

function startQuiz(mode = quizState.mode, count = quizState.count) {
  quizState.mode = mode;
  quizState.count = count;
  quizState.questions = buildQuizQuestions(mode, count);
  quizState.currentIndex = 0;
  quizState.correctCount = 0;
  quizState.answered = false;
  quizState.records = [];
  $("quizStartView").classList.add("hidden");
  $("quizPlayView").classList.remove("hidden");
  $("quizResultView").classList.add("hidden");
  $("quizBackSetupBtn").classList.remove("hidden");
  $("quizRestartBtn").classList.add("hidden");
  $("quizNextBtn").classList.add("hidden");
  $("quizScoreLive").textContent = "目前得分：0 分";
  renderQuizQuestion();
}

function renderQuizQuestion() {
  const q = quizState.questions[quizState.currentIndex];
  const total = quizState.questions.length;
  if (!q) return;
  quizState.answered = false;
  $("quizProgressText").textContent = `第 ${toChineseNum(quizState.currentIndex + 1)} 題 / 共 ${toChineseNum(total)} 題`;
  $("quizProgressFill").style.width = `${((quizState.currentIndex + 1) / total) * 100}%`;
  const badge = $("quizGroupBadge");
  badge.textContent = q.group;
  badge.className = `badge ${groupBadgeClass(q.group)}`;
  $("quizQuestionText").textContent = q.question;
  $("quizFeedback").classList.add("hidden");
  $("quizNextBtn").classList.add("hidden");
  const labels = ["A", "B", "C", "D"];
  $("quizOptions").innerHTML = q.options
    .map((opt, idx) => `<button type="button" class="quiz-opt-btn" data-opt-idx="${idx}"><span class="quiz-opt-label">${labels[idx]}</span><span>${escapeHtml(opt)}</span></button>`)
    .join("");
}

$("quizOptions").addEventListener("click", (e) => {
  const btn = e.target.closest(".quiz-opt-btn");
  if (!btn || quizState.answered) return;
  quizState.answered = true;
  const chosenIdx = Number(btn.dataset.optIdx);
  const q = quizState.questions[quizState.currentIndex];
  const isCorrect = chosenIdx === q.answer;
  if (isCorrect) quizState.correctCount += 1;
  quizState.records.push({ q, chosenIdx, isCorrect });

  $("quizOptions").querySelectorAll(".quiz-opt-btn").forEach((b, idx) => {
    b.disabled = true;
    if (idx === q.answer) b.classList.add("is-correct");
    else if (idx === chosenIdx && !isCorrect) b.classList.add("is-wrong");
  });

  const fb = $("quizFeedback");
  fb.className = `quiz-feedback ${isCorrect ? "ok" : "err"}`;
  $("quizFeedbackTitle").textContent = isCorrect ? "✔ 答對了！" : `💡 正確答案為（${["A", "B", "C", "D"][q.answer]}）`;
  $("quizFeedbackBody").innerHTML = `
    <div>法規／實務解析：${escapeHtml(q.explanation)}</div>
    ${q.source ? `<div style="margin-top:6px;font-weight:700;color:#1e3a5f;">📌 出處：${escapeHtml(q.source)}</div>` : ""}
  `;
  const scoreNow = Math.round((quizState.correctCount / (quizState.questions.length || 10)) * 100);
  $("quizScoreLive").textContent = `目前得分：${scoreNow} 分（已答對 ${quizState.correctCount} 題）`;
  const nextBtn = $("quizNextBtn");
  nextBtn.textContent = quizState.currentIndex + 1 >= quizState.questions.length ? "🏆 查看總結與頒獎" : "下一題 ➜";
  nextBtn.classList.remove("hidden");
});

$("quizNextBtn").addEventListener("click", () => {
  if (quizState.currentIndex + 1 < quizState.questions.length) { quizState.currentIndex += 1; renderQuizQuestion(); }
  else showQuizResult();
});

function showQuizResult() {
  const total = quizState.questions.length || 10;
  const score = Math.round((quizState.correctCount / total) * 100);
  let trophy = "🌟", rank = "再接再厲", praise = "每一點都是實務寶貴經驗，透過下方解析複習後，實務功力一定會更加精進！", tierClass = "tier-encourage";
  if (score === 100) { trophy = "🏆"; rank = "非常熟悉"; praise = "非常熟悉！您對矯正實務與法令規定瞭若指掌，堪稱業務典範！"; tierClass = ""; }
  else if (score >= 90) { trophy = "🥇"; rank = "太棒了"; praise = "太棒了！表現相當優異，實務判斷與法規掌握十分精準！"; tierClass = ""; }
  else if (score >= 80) { trophy = "🥈"; rank = "很厲害"; praise = "很厲害！您已具備相當紮實的實務與法令基礎，繼續保持！"; tierClass = "tier-silver"; }
  else if (score >= 60) { trophy = "🎖️"; rank = "表現不錯"; praise = "表現不錯，穩紮穩打！複習一下下方重點解析，下次一定輕鬆高分！"; tierClass = "tier-encourage"; }

  $("quizPlayView").classList.add("hidden");
  $("quizResultView").classList.remove("hidden");
  $("quizNextBtn").classList.add("hidden");
  $("quizRestartBtn").classList.remove("hidden");

  $("awardStage").className = `award-stage ${tierClass}`.trim();
  $("awardTrophy").textContent = trophy;
  $("awardRank").textContent = rank;
  $("awardScore").textContent = String(score);
  $("awardCorrectCount").textContent = String(quizState.correctCount);
  $("awardTotalCount").textContent = String(total);
  $("awardPraise").textContent = praise;
  $("quizScoreLive").textContent = `測驗完成｜最終得分：${score} 分`;

  const labels = ["A", "B", "C", "D"];
  $("quizReviewList").innerHTML = quizState.records
    .map(
      (rec, i) => `
      <div class="quiz-review-item ${rec.isCorrect ? "correct" : "wrong"}">
        <div class="quiz-review-q">${rec.isCorrect ? "✔" : "✘"} 第 ${toChineseNum(i + 1)} 題【${escapeHtml(rec.q.group)}】：${escapeHtml(rec.q.question)}</div>
        <div class="quiz-review-ans">正確答案：（${labels[rec.q.answer]}）${escapeHtml(rec.q.options[rec.q.answer])}${!rec.isCorrect ? `｜您的作答：（${labels[rec.chosenIdx]}）${escapeHtml(rec.q.options[rec.chosenIdx])}` : ""}</div>
        <div class="quiz-review-exp">${escapeHtml(rec.q.explanation)}</div>
        ${rec.q.source ? `<div style="margin-top:4px;font-size:12.5px;font-weight:700;color:#1e3a5f;">📌 出處：${escapeHtml(rec.q.source)}</div>` : ""}
      </div>`
    )
    .join("");
}

$("openQuizBtn").addEventListener("click", () => { $("quizModal").classList.remove("hidden"); showQuizStartView(); });
$("quizBackSetupBtn").addEventListener("click", showQuizStartView);
$("quizRestartBtn").addEventListener("click", () => startQuiz(quizState.mode, quizState.count));
document.querySelectorAll(".quiz-mode-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    quizState.mode = btn.dataset.quizMode;
    document.querySelectorAll(".quiz-mode-btn").forEach((b) => b.classList.toggle("active", b.dataset.quizMode === quizState.mode));
  });
});
document.querySelectorAll(".quiz-count-card").forEach((card) => {
  card.addEventListener("click", () => startQuiz(quizState.mode, Number(card.dataset.quizCount) || 10));
});

// ---------- Init ----------
startRocClock();
initStatsAndTabs();
refreshAll();
