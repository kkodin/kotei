/* マスタを合わせる仕組み（2026-11-16 開発環境の整理：合わせ方はここ1か所だけ）
   人：
     人.json        … 毎朝、01_マスタ抽出\人を作る.py が作る（配置表の名簿＋作業員名簿）。ここは手で直さない（作り直すと戻る）
                      { 形式:"人", 作成, 人:[{ 名前, ふりがな, 区分:"社員"|"従業員"|"外注", 会社, 職種, 元:["配置表","作業員名簿"], 回数 }], 違い:[{ 名前, 内容 }] }
     人_手直し.json … 名簿の画面（meibo/）が書く。名前ごとの直し・足した人・最後の月（退職）
                      { 形式:"人_手直し", 人:{ "<名前（空白なし）>": { 名前, ふりがな, 区分, 会社, 職種, 最後の月, 外す, 追加, メモ, 更新, 更新者 } } }
     退職者.json    … 前からある退職の一覧（{ 人:[{ 名前, 最後の月 }] }）。人_手直し の「最後の月」が無い人だけ使う
   HX.people(人, 手直し, 退職者) → [{ 名前, ふりがな, 区分, 会社, 職種, 最後の月, 外す, 元, 直した:[項目], 追加 }]
   HX.activeOn(p, "YYYY-MM") … その月に候補へ出してよいか（最後の月の次の月から出さない・外した人は出さない） */
window.HX = window.HX || {};
(function (HX) {
  const key = s => String(s || "").replace(/[\s　]/g, "");
  HX.nameKey = key;
  // 2026-12-04 ユーザー：業者・作業員のマスタを直して共有する。施工体制台帳の作業員名簿に使う項目も、人ごとに1か所（人_手直し.json）に持つ
  HX.PEOPLE_MORE = ["会社ふりがな", "生年月日", "経験年数", "免許", "技能講習", "特別安全教育", "健康診断受診日"];
  const FIELDS = ["名前", "ふりがな", "区分", "会社", "職種", ...HX.PEOPLE_MORE];
  HX.people = function (base, fix, ret) {
    const out = new Map();
    for (const p of (base && base.人) || []) out.set(key(p.名前), { ...p, 元: p.元 || [], 直した: [] });
    for (const r of (ret && ret.人) || []) { const k = key(r.名前), p = out.get(k); if (p && r.最後の月) p.最後の月 = r.最後の月; }
    const fx = (fix && fix.人) || {};
    for (const [k0, f] of Object.entries(fx)) {
      const k = key(k0);
      let p = out.get(k);
      if (!p) { if (!f.追加) continue; p = { 名前: f.名前 || k0, 元: ["手で足した"], 直した: [], 追加: true }; out.set(k, p); }
      for (const c of FIELDS) if (f[c] != null && f[c] !== "" && f[c] !== p[c]) { p[c] = f[c]; p.直した.push(c); }
      if ("最後の月" in f) { p.最後の月 = f.最後の月 || ""; if (f.最後の月) p.直した.push("最後の月"); }
      if (f.外す) { p.外す = true; p.直した.push("外す"); }
      if (p.追加) p.直した = p.直した.filter(c => c === "外す" || c === "最後の月");   // 足した人は「足した」と出す（直したとは出さない）
      if (f.メモ) p.メモ = f.メモ;
      p.更新 = f.更新; p.更新者 = f.更新者;
    }
    const order = { 社員: 0, 従業員: 1, 外注: 2 };
    return [...out.values()].sort((a, b) => (order[a.区分] ?? 3) - (order[b.区分] ?? 3) || String(a.会社 || "").localeCompare(String(b.会社 || ""), "ja") || String(a.ふりがな || a.名前).localeCompare(String(b.ふりがな || b.名前), "ja"));
  };
  HX.activeOn = (p, ym) => !p.外す && !(p.最後の月 && ym > p.最後の月);

  /* 現場・外注・機械・元請・工種・材料（2026-11-21 ユーザー：マスターを直す機能をランチャーに。人の名簿と同じ形）
     元の一覧（毎朝作るもの・ほかのアプリが持つもの）は直さず、工程データ\マスタ\〈種類〉_手直し.json に直し・足した・外した を置く。
       { 形式:"現場_手直し", 版:1, 行:{ "<キー>": { 〈項目〉…, 追加, 外す, メモ, 更新, 更新者 } } }
       キー：元の行から決める（現場＝"c:"+工事コード・無ければ "n:"+名前、外注・元請＝"n:"+名前、機械＝"i:"+機械の id）。足した行は "a:"+作った時刻
       工種・材料は元の一覧が無いので、手で足した行だけ（ファイルは 工種.json・材料.json）。
     HX.mergeRows(元の行, 手直し, キーの関数, 項目) → [{ …, _k, 元, 直した:[項目], 追加, 外す }]（どのアプリも同じ結果にするため、合わせ方はここだけ） */
  HX.normName = s => String(s ?? "").normalize("NFKC").replace(/株式会社|\(株\)|有限会社|\(有\)|合同会社|\(同\)/g, "").replace(/[\s　・()（）［］\[\]]/g, "").toLowerCase();
  HX.mergeRows = function (base, fix, keyOf, fields) {
    const out = new Map();
    for (const r of base || []) { const k = keyOf(r); if (!k || out.has(k)) continue; out.set(k, { ...r, _k: k, 元: r.元 || [], 直した: [] }); }
    for (const [k, f] of Object.entries((fix && fix.行) || {})) {
      let r = out.get(k);
      if (!r) { if (!f.追加) continue; r = { _k: k, 元: ["手で足した"], 直した: [], 追加: true }; out.set(k, r); }
      for (const c of fields) if (f[c] != null && f[c] !== (r[c] ?? "")) { r[c] = f[c]; if (!r.追加) r.直した.push(c); }
      if (f.外す) r.外す = true;
      if (f.完了) r.完了 = true;
      if (f.メモ) r.メモ = f.メモ;
      r.更新 = f.更新; r.更新者 = f.更新者;
    }
    return [...out.values()];
  };
  HX.liveRows = rows => rows.filter(r => !r.外す);   // 候補に出してよい行

  /* 現場の印（2027-01-02 利用者の指示：マスターの現場に 完了・削除 のチェック。付けた現場は、ほかのアプリの現場の候補に出さない）
     HX.genbaMark(マスタ\現場_手直し.json の中身, 現場一覧.json の現場) → 関数。現場（コード・名前・略称・正式名）を渡すと "削除"／"完了"／"" を返す。
     工事コードがあればコードで、無ければ名前で見る。同じ名前で印の無い現場が一覧にあれば、名前では当てない。もう書いてある日報・予定は変わらない（候補に出すときだけ使う） */
  HX.genbaMark = function (fix, list) {
    const C = new Map(), N = new Map(), X = new Map(), 生 = new Set(), nm = HX.normName;
    for (const [k, f] of Object.entries((fix && fix.行) || {})) { const m = f.外す ? "削除" : f.完了 ? "完了" : ""; if (!m) continue; if (k.startsWith("c:")) C.set(k.slice(2), m); else if (k.startsWith("n:")) X.set(k.slice(2), m); if (f.名前) (k.startsWith("c:") ? N : X).set(nm(f.名前), m); }
    for (const g of list || []) { const m = g.コード ? C.get(String(g.コード)) : X.get(nm(g.名前)); for (const n of [g.名前, g.正式名]) if (nm(n)) { if (m) N.set(nm(n), m); else { 生.add(nm(n)); if (g.コード) 生.add("c:" + g.コード); } } }
    return x => { if (!x || !(C.size || X.size)) return ""; const c = String(x.コード || ""), ns = [x.名前, x.略称, x.正式名].map(nm).filter(Boolean); if (c && C.has(c)) return C.get(c); if (c && 生.has("c:" + c)) return ""; for (const n of ns) { if (生.has(n)) continue; if (X.has(n)) return X.get(n); if (!c && N.has(n)) return N.get(n); } return ""; };
  };

  /* 業者（外注）の一覧（2026-12-04 ユーザー：配置表の外注業者＋手で足す。マスター画面の「外注」タブと同じ合わせ方）
     HX.gaichu(工程データ\マスタ.json, マスタ\人.json, マスタ\外注_手直し.json) → [{ 名前, 略称, ふりがな, 職種, 別名, 元, 人数, _k, 外す … }] */
  HX.gaichuKey = r => r.名前 ? "n:" + HX.normName(r.名前) : null;
  HX.gaichu = function (kotei, hito, fix) {
    const m = new Map(), add = (name, src) => { const k = HX.normName(name); if (!k) return null; let r = m.get(k); if (!r) { r = { 名前: name, 元: [], 人数: 0 }; m.set(k, r); } if (!r.元.includes(src)) r.元.push(src); return r; };
    for (const n of (kotei && kotei.外注業者) || []) add(n, "配置表");
    for (const p of (hito && hito.人) || []) if (p.区分 === "外注" && p.会社) { const r = add(p.会社, "作業員名簿"); if (r) r.人数++; }
    return HX.mergeRows([...m.values()], fix, HX.gaichuKey, ["名前", "略称", "ふりがな", "職種", "別名"]);
  };
  /* 人の手直しを書く（名簿の画面・詳細日報の名前一覧から）。書く直前に読み直して、渡した人の分だけ入れる（eTag。同時に直しても消し合わない）
     changes：{ "<名前>": { 項目: 値 … } }。元（人.json）と同じ値の項目は書かない（元が直ったときに追いつくように）。
     追加：元にいない人は 追加:true で足す（区分 が無ければ "外注"） */
  HX.savePeople = async function (st, changes, me) {
    const stamp = (() => { const d = new Date(), p = n => String(n).padStart(2, "0"); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`; })();
    for (let i = 0; i < 3; i++) {
      const [cur, b] = await Promise.all([st.get("人_手直し.json"), st.get("人.json").catch(() => null)]);
      const data = cur ? cur.data : { 形式: "人_手直し", 版: 1, 説明: "名簿の画面（meibo/）などが書く。人.json への直し・足した人・最後の月（退職）", 人: {} };
      data.人 = data.人 || {};
      const base = new Map((((b && b.data) || {}).人 || []).map(p => [key(p.名前), p]));
      let n = 0;
      for (const [name, ch] of Object.entries(changes)) {
        const k = key(name); if (!k) continue;
        const bp = base.get(k), ent = { ...(data.人[k] || {}) };
        if (!bp && !ent.追加) { ent.追加 = true; ent.名前 = name; if (!ent.区分 && !ch.区分) ent.区分 = "外注"; }
        for (const [c, v0] of Object.entries(ch)) { const v = v0 == null ? "" : String(v0); if (bp && v === String(bp[c] ?? "")) delete ent[c]; else ent[c] = v; }
        const left = Object.keys(ent).filter(c => !["更新", "更新者"].includes(c));
        if (left.length) data.人[k] = { ...ent, 更新: stamp, 更新者: me || "" }; else delete data.人[k];
        n++;
      }
      try { await st.put("人_手直し.json", data, cur ? cur.eTag : null); return { n, fix: data }; }
      catch (e) { if ((e.status === 412 || e.status === 409) && i < 2) continue; throw e; }
    }
  };
})(window.HX);
