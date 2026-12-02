// 本檔存放「116年1月起每月新增匯入」的宣達事項（純網頁免Python累加檔，絕不覆蓋 bulletins-data.js 內 100-115年資料）
// 同時向下相容第一版格式 (extraItems / window.BULLETINS_DATA.items) 自動轉換載入至第二版
(function () {
  const customItems = [];
  const legacyV1Items = []; // 若有第一版 custom-bulletins.js 的 extraItems 可直接貼入此陣列

  function normalizeFromV1(it, idx) {
    if (it && it.group_name) return it;
    const yr = Number(it.year || 0);
    const mo = Number(it.month || 0);
    const kws = Array.isArray(it.keywords) ? it.keywords.join("、") : (it.keywords || "");
    return {
      id: it.id || (900000 + idx),
      group_name: it.group || "安全督導組",
      roc_year: yr,
      roc_month: mo,
      period_label: it.ymLabel || (yr > 0 ? `${yr}年${mo}月` : ""),
      item_no: String(it.itemNo || "1"),
      chapter_id: it.category || "ch01",
      title: it.title || "宣達事項",
      content: it.content || "",
      doc_numbers: it.docRef || "",
      tags: kws,
      source_file: "第一版匯入遷移",
      attachment_name: "",
      attachment_path: "",
      ocr_text: "",
      attachments: [],
    };
  }

  const allExtra = customItems.concat(legacyV1Items.map(normalizeFromV1));
  if (window.BULLETINS_DATA && Array.isArray(window.BULLETINS_DATA.items) && window.BULLETINS_DATA.items.length) {
    allExtra.push(...window.BULLETINS_DATA.items.map(normalizeFromV1));
  }

  if (Array.isArray(window.STATIC_BULLETINS) && allExtra.length) {
    const groupRank = { "安全督導組": 1, "綜合規劃組": 2, "教化輔導組": 3, "後勤資源組": 4, "矯正醫療組": 5 };
    const seen = new Set(window.STATIC_BULLETINS.map((x) => `${x.group_name}|${x.roc_year}|${x.roc_month}|${(x.content || "").slice(0, 50)}`));
    const deduped = allExtra.filter((x) => {
      const k = `${x.group_name}|${x.roc_year}|${x.roc_month}|${(x.content || "").slice(0, 50)}`;
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
    const merged = deduped.concat(window.STATIC_BULLETINS);
    merged.sort((a, b) => {
      if ((b.roc_year || 0) !== (a.roc_year || 0)) return (b.roc_year || 0) - (a.roc_year || 0);
      if ((b.roc_month || 0) !== (a.roc_month || 0)) return (b.roc_month || 0) - (a.roc_month || 0);
      const ga = groupRank[a.group_name] || 9;
      const gb = groupRank[b.group_name] || 9;
      if (ga !== gb) return ga - gb;
      return (a.id || 0) - (b.id || 0);
    });
    window.STATIC_BULLETINS = merged;
  }
})();
