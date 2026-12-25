import { useEffect, useMemo, useRef, useState } from "react";
import Encoding from "encoding-japanese";
import * as XLSX from "xlsx";
import { Check, ChevronDown, Download, FileSpreadsheet, Filter, Search, Upload, X } from "lucide-react";
import { toast } from "sonner";

type Product = {
  id: number;
  supplier: string;
  code: string;
  name: string;
  price: number | string | null;
  originalPrice: number | string | null;
  listPrice: number | string | null;
  purchaseCost: number | string | null;
  purchaseExpense: number | string | null;
  expense: number | string | null;
  shipping: number | string | null;
  packing: number | string | null;
  profit: number | string | null;
  profitRate: number | string | null;
  grossProfit: number | string | null;
  grossProfitRate: number | string | null;
  yahooCode: string;
  selected: boolean;
};

const num = (v: unknown) => {
  const n = Number(v);
  return Number.isFinite(n) ? n : null;
};
const yen = (v: unknown) => {
  const n = num(v);
  return n === null ? null : Math.trunc(n);
};
const money = (v: unknown) => {
  const n = num(v);
  return n === null ? "—" : `¥${Math.trunc(n).toLocaleString("ja-JP")}`;
};
const rate = (v: unknown) => {
  const n = num(v);
  return n === null ? "—" : `${(n <= 1 ? n * 100 : n).toFixed(1)}%`;
};
const splitYahooCodes = (value: string) =>
  value
    .split(/[,、]+/)
    .map(code => code.trim())
    .filter(Boolean);
const isPriceChanged = (p: Product) =>
  String(p.price ?? "") !== String(p.originalPrice ?? "");
const calculateProduct = (p: Product, rateValue: number, recalculateExpense = true): Product => {
  const price = num(p.price);
  if (price === null) return p;
  const expense = yen(recalculateExpense ? price * rateValue : (num(p.expense) ?? 0)) ?? 0;
  const purchase = num(p.purchaseCost) ?? 0;
  const purchaseExpense = num(p.purchaseExpense) ?? 0;
  const shipping = num(p.shipping) ?? 0;
  const packing = num(p.packing) ?? 0;
  const profit = Math.trunc(price - expense - purchase - purchaseExpense - shipping - packing);
  const grossProfit = Math.trunc(price - purchase - purchaseExpense);
  return {
    ...p,
    expense,
    profit,
    profitRate: profit / price,
    grossProfit,
    grossProfitRate: grossProfit / price,
  };
};
function EditableValue({ value, onChange, className = "" }: { value: unknown; onChange: (value: string) => void; className?: string }) {
  const isRate = className.includes("rate");
  const numeric = num(value);
  const displayValue = value == null ? "" : isRate
    ? (numeric === null ? String(value) : `${(numeric <= 1 ? numeric * 100 : numeric).toFixed(1)}%`)
    : (numeric === null ? String(value) : String(Math.trunc(numeric)));
  return <input className={`inline-input number-input ${className}`} value={displayValue} onChange={e => onChange(e.target.value)} onBlur={e => {
    const raw = e.currentTarget.value.trim();
    if (!raw) return;
    if (isRate) {
      const hasPercent = raw.endsWith("%");
      const parsed = Number(raw.replace(/%$/, ""));
      if (Number.isFinite(parsed)) onChange(String(Number(((hasPercent || parsed > 1) ? parsed / 100 : parsed).toFixed(4))));
      return;
    }
    const parsed = Number(raw);
    if (Number.isFinite(parsed)) onChange(String(Math.trunc(parsed)));
  }} />;
}
const tableColumns = [["supplier","仕入先"],["code","商品コード"],["name","商品名"],["listPrice","定価"],["price","販売価格"],["purchaseCost","仕入価格"],["purchaseExpense","仕入経費"],["expense","経費"],["shipping","送料"],["packing","梱包費用"],["profit","利益"],["profitRate","利益率"],["grossProfit","粗利"],["grossProfitRate","粗利益率"],["yahooCode","Yahoo!商品コード"],["productStatus","状態"]] as const;
type ColumnKey = typeof tableColumns[number][0];

const fieldIndex = (headers: string[], terms: string[]) =>
  headers.findIndex(h => terms.some(t => h.includes(t)));

function rowsToProducts(rows: any[][], supplier: string, startId: number) {
  if (!rows.length) return [];
  const headers = rows[0].map(x => String(x ?? "").trim());
  const ci = fieldIndex(headers, ["商品コード", "品番"]);
  const ni = fieldIndex(headers, ["商品名", "品名"]);
  const secondHeaders = (rows[1] ?? []).map(x => String(x ?? "").trim());
  const priceAfterIndex = headers.findIndex((h, i) => `${h} ${secondHeaders[i] ?? ""}`.includes("値上後"));
  const pi = priceAfterIndex >= 0 ? priceAfterIndex : fieldIndex(headers, ["ネット販売価格", "販売価格"]);
  const li = fieldIndex(headers, ["定価"]);
  const purchaseI = fieldIndex(headers, ["仕入価格"]);
  const purchaseExpenseI = fieldIndex(headers, ["仕入経費"]);
  const expenseI = fieldIndex(headers, ["経費"]);
  const shippingI = fieldIndex(headers, ["送料"]);
  const packingI = fieldIndex(headers, ["梱包"]);
  const profitI = fieldIndex(headers, ["利益"]);
  const ri = fieldIndex(headers, ["利益率"]);
  const grossProfitI = fieldIndex(headers, ["粗利"]);
  const grossProfitRateI = fieldIndex(headers, ["粗利益率"]);
  let yi = fieldIndex(headers, ["Yahoo"]);
  if (yi < 0) yi = fieldIndex(headers, ["楽天"]);

  return rows.slice(1).flatMap((r: any[], i) => {
    const val = (j: number) => (j >= 0 ? r[j] : null);
    const code = val(ci);
    const name = val(ni);
    if (
      (code == null || String(code).trim() === "") &&
      (name == null || String(name).trim() === "")
    ) return [];
    if (["税込", "税別", "商品コード"].includes(String(name).trim())) return [];
    return [{
      id: startId + i,
      supplier,
      code: String(code ?? ""),
      name: String(name ?? "").trim(),
      price: yen(val(pi)),
      originalPrice: yen(val(pi)),
      listPrice: yen(val(li)),
      purchaseCost: yen(val(purchaseI)),
      purchaseExpense: yen(val(purchaseExpenseI)),
      expense: yen(val(expenseI)),
      shipping: yen(val(shippingI)),
      packing: yen(val(packingI)),
      profit: yen(val(profitI)),
      profitRate: val(ri),
      grossProfit: yen(val(grossProfitI)),
      grossProfitRate: val(grossProfitRateI),
      yahooCode: String(val(yi) ?? ""),
      selected: false,
    }];
  });
}

export default function Home() {
  const [products, setProducts] = useState<Product[]>([]);
  const [query, setQuery] = useState("");
  const [supplier, setSupplier] = useState("すべて");
  const [onlyMissing, setOnlyMissing] = useState(false);
  const [onlyYahoo, setOnlyYahoo] = useState(false);
  const [status, setStatus] = useState("すべて");
  const [page, setPage] = useState(1);
  const [importName, setImportName] = useState("元データ");
  const [expenseRate, setExpenseRate] = useState("0.25");
  const [showAddForm, setShowAddForm] = useState(false);
  const [newProduct, setNewProduct] = useState({ supplier: "", code: "", name: "", listPrice: "", price: "", purchaseCost: "", yahooCode: "" });
  const [visibleColumns, setVisibleColumns] = useState<Record<ColumnKey, boolean>>(() => {
    try { const saved = localStorage.getItem("yahoo-item-visible-columns-v1"); if (saved) return { ...Object.fromEntries(tableColumns.map(([key]) => [key, true])), ...JSON.parse(saved) }; } catch {}
    return Object.fromEntries(tableColumns.map(([key]) => [key, true])) as Record<ColumnKey, boolean>;
  });
  const showColumn = (key: ColumnKey) => visibleColumns[key] !== false;
  const toggleColumn = (key: ColumnKey, checked: boolean) => setVisibleColumns(current => {
    const next = { ...current, [key]: checked };
    try { localStorage.setItem("yahoo-item-visible-columns-v1", JSON.stringify(next)); } catch {}
    return next;
  });
  const inputRef = useRef<HTMLInputElement>(null);
  const pageSize = 12;

  useEffect(() => {
    try {
      const saved = localStorage.getItem("yahoo-item-products-v1");
      if (saved) {
        const parsed = JSON.parse(saved) as Product[];
        if (Array.isArray(parsed) && parsed.length) {
          setProducts(parsed.map(p => {
            const next = { ...p };
            (["price", "originalPrice", "listPrice", "purchaseCost", "purchaseExpense", "expense", "shipping", "packing", "profit", "grossProfit"] as const)
              .forEach(key => { const value = yen(next[key]); if (value !== null) (next as any)[key] = value; });
            return next;
          }));
          return;
        }
      }
    } catch {
      // If saved browser data is damaged, fall back to the bundled master.
    }
    fetch(`${import.meta.env.BASE_URL}products.json`)
      .then(r => {
        if (!r.ok) throw new Error("products.json could not be loaded");
        return r.json();
      })
      .then((d: Product[]) => setProducts(d.map(x => {
        const next = { ...x, originalPrice: x.price, selected: false };
        (["price", "originalPrice", "listPrice", "purchaseCost", "purchaseExpense", "expense", "shipping", "packing", "profit", "grossProfit"] as const)
          .forEach(key => { const value = yen(next[key]); if (value !== null) (next as any)[key] = value; });
        return next;
      })))
      .catch(() => toast.error("初期データを読み込めませんでした"));
  }, []);

  useEffect(() => {
    if (products.length) {
      try { localStorage.setItem("yahoo-item-products-v1", JSON.stringify(products)); }
      catch { toast.error("ブラウザ保存容量が不足しています。データをCSV出力して保管してください。"); }
    }
  }, [products]);

  const suppliers = useMemo(
    () => ["すべて", ...Array.from(new Set(products.map(p => p.supplier)))],
    [products],
  );
  const filtered = useMemo(() => products.filter(p => {
    const q = query.toLowerCase();
    const hit = !q || [p.code, p.name, p.supplier, p.yahooCode]
      .some(x => String(x ?? "").toLowerCase().includes(q));
    const missing = !onlyMissing || !p.yahooCode || !p.price;
    const hasYahooCode = !onlyYahoo || Boolean(p.yahooCode.trim());
    const st = status === "すべて" ||
      (status === "選択中" && p.selected) ||
      (status === "未選択" && !p.selected) ||
      (status === "CSV出力予定" && p.selected);
    return hit && (supplier === "すべて" || p.supplier === supplier) && missing && hasYahooCode && st;
  }), [products, query, supplier, onlyMissing, onlyYahoo, status]);

  const pages = Math.max(1, Math.ceil(filtered.length / pageSize));
  const visible = filtered.slice((page - 1) * pageSize, page * pageSize);
  const selected = products.filter(p => p.selected);
  const changedSelected = selected.filter(isPriceChanged);
  const exportableSelected = selected.filter(p => p.yahooCode.trim() && num(p.price) !== null);
  const missing = changedSelected.filter(p => !p.name || !p.price || !p.yahooCode.trim());

  const update = (id: number, key: keyof Product, value: any) =>
    setProducts(ps => ps.map(p => {
      if (p.id !== id) return p;
      const next = { ...p, [key]: value };
      const recalculateKeys: Array<keyof Product> = ["price", "purchaseCost", "purchaseExpense", "shipping", "packing"];
      if (key === "expense") return calculateProduct(next, num(expenseRate) ?? 0.25, false);
      return recalculateKeys.includes(key) ? calculateProduct(next, num(expenseRate) ?? 0.25) : next;
    }));
  const addProduct = () => {
    if (!newProduct.name.trim() && !newProduct.code.trim()) {
      toast.error("商品名または商品コードを入力してください");
      return;
    }
    const price = yen(newProduct.price);
    const nextId = products.reduce((max, p) => Math.max(max, Number(p.id) || 0), 0) + 1;
    const product: Product = {
      id: nextId, supplier: newProduct.supplier.trim() || "未設定",
      code: newProduct.code.trim(), name: newProduct.name.trim(),
      price, originalPrice: price, listPrice: yen(newProduct.listPrice),
      purchaseCost: yen(newProduct.purchaseCost), purchaseExpense: 0,
      expense: 0, shipping: 0, packing: 0, profit: null, profitRate: null,
      grossProfit: null, grossProfitRate: null, yahooCode: newProduct.yahooCode.trim(),
      selected: false,
    };
    const calculated = calculateProduct(product, num(expenseRate) ?? 0.25);
    setProducts(ps => [...ps, calculated]);
    setQuery(""); setSupplier("すべて"); setStatus("すべて");
    setPage(Math.max(1, Math.ceil((products.length + 1) / pageSize)));
    setNewProduct({ supplier: "", code: "", name: "", listPrice: "", price: "", purchaseCost: "", yahooCode: "" });
    setShowAddForm(false);
    toast.success("新しい商品を追加しました");
  };

  const updateExpenseRate = (value: string) => {
    setExpenseRate(value);
    const nextRate = num(value);
    if (nextRate === null) return;
    setProducts(ps => ps.map(p => calculateProduct(p, nextRate)));
  };
  const selectVisible = (checked: boolean) =>
    setProducts(ps => ps.map(p => filtered.some(f => f.id === p.id) ? { ...p, selected: checked } : p));

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    let id = products.length + 1;
    const incoming: Product[] = [];
    wb.SheetNames.forEach(s => {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[s], { header: 1, defval: null }) as any[][];
      const got = rowsToProducts(rows, s, id);
      id += got.length;
      incoming.push(...got);
    });
    let updated = 0;
    let added = 0;
    const keyOf = (p: Product) => [p.code, ...splitYahooCodes(p.yahooCode)].map(v => v.trim()).filter(Boolean);
    const incomingKeys = new Map<string, Product>();
    incoming.forEach(p => keyOf(p).forEach(key => incomingKeys.set(key, p)));
    const next = products.map(existing => {
      const match = keyOf(existing).map(key => incomingKeys.get(key)).find(Boolean);
      if (!match || match.price == null || String(match.price).trim() === "") return existing;
      if (String(existing.price ?? "") === String(match.price)) return existing;
      updated += 1;
      return { ...existing, ...match, id: existing.id, originalPrice: existing.originalPrice, selected: true };
    });
    const existingKeys = new Set(next.flatMap(keyOf));
    incoming.forEach(p => {
      if (!keyOf(p).some(key => existingKeys.has(key))) {
        next.push({ ...p, id: next.length + 1, originalPrice: p.price, selected: false });
        added += 1;
      }
    });
    setProducts(next);
    setImportName(file.name);
    setPage(1);
    toast.success(`${updated}件の価格を更新しました${added ? `・新規${added}件を追加しました` : ""}`);
    e.target.value = "";
  };

  const download = () => {
    if (!selected.length) { toast.error("CSV出力する商品をチェックしてください"); return; }
    if (!exportableSelected.length) { toast.error("選択商品のYahoo!商品コードと販売価格を確認してください"); return; }
    const exportRows = exportableSelected.flatMap(p => splitYahooCodes(p.yahooCode).map(code => [code, String(num(p.price) ?? 0)]));
    const lines = [["code", "price"], ...exportRows].map(row => row.map(v => `"${String(v ?? "").replaceAll('"', '""')}"`).join(","));
    const utf8 = Array.from(new TextEncoder().encode(lines.join("\r\n")));
    const sjis = Encoding.convert(utf8, { to: "SJIS", from: "UTF8", type: "array" });
    const blob = new Blob([new Uint8Array(sjis)], { type: "text/csv;charset=shift_jis" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `yahoo_item_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(a.href);
    const skipped = selected.length - exportableSelected.length;
    toast.success(`${exportRows.length}行をYahoo!用CSV（Shift-JIS）に出力しました${skipped ? `（コード・価格未設定の${skipped}件は除外）` : ""}`);
  };

  return <div className="app-shell">
    <aside className="sidebar">
      <div className="brand"><div className="brand-mark">Y!</div><div><strong>商品台帳</strong><span>YAHOO! ITEM DESK</span></div></div>
      <nav><div className="nav-item active"><FileSpreadsheet size={17}/>商品一覧</div><div className="nav-item"><Download size={17}/>CSV出力</div></nav>
      <div className="side-note"><span className="dot"/>作業データ<br/><b>{products.length.toLocaleString()}件</b></div>
    </aside>
    <main className="workspace">
      <header className="topbar"><div><div className="eyebrow">商品管理 / INVENTORY</div><h1>商品一覧</h1><p>登録前に、抜け漏れを確認。</p></div><div className="top-actions"><input ref={inputRef} type="file" accept=".xlsx,.xls,.xlsm,.csv" hidden onChange={handleFile}/><button className="button secondary" onClick={() => inputRef.current?.click()}><Upload size={16}/> 値上げExcelを比較</button><button className="button secondary" onClick={() => setShowAddForm(v => !v)}>＋ 商品を手動追加</button><button className="button primary" onClick={download}><Download size={16}/> Yahoo!用CSVを出力</button></div></header>
      <section className="summary"><div><span>取込ファイル</span><b className="file-label">{importName}</b></div><div><span>全商品</span><b>{products.length.toLocaleString()}<small> 件</small></b></div><div><span>表示中</span><b>{filtered.length.toLocaleString()}<small> 件</small></b></div><div><span>価格変更・出力対象</span><b className="teal">{changedSelected.length.toLocaleString()}<small> 件</small></b></div><div><span>確認が必要</span><b className={missing.length ? "warning" : "ok"}>{missing.length.toLocaleString()}<small> 件</small></b></div></section>
      <section className="toolbar"><div className="searchbox"><Search size={17}/><input value={query} onChange={e => { setQuery(e.target.value); setPage(1); }} placeholder="商品コード・商品名・仕入先を検索"/></div><select value={supplier} onChange={e => { setSupplier(e.target.value); setPage(1); }}>{suppliers.map(s => <option key={s}>{s}</option>)}</select><select value={status} onChange={e => { setStatus(e.target.value); setPage(1); }}><option>すべて</option><option>選択中</option><option>未選択</option><option>CSV出力予定</option></select><label className="check-filter"><input type="checkbox" checked={onlyYahoo} onChange={e => { setOnlyYahoo(e.target.checked); setPage(1); }}/><Check size={15}/> Yahoo!商品コードあり</label><label className="check-filter"><input type="checkbox" checked={onlyMissing} onChange={e => { setOnlyMissing(e.target.checked); setPage(1); }}/><Filter size={15}/> 未設定だけ</label><label className="rate-field">経費率<input type="number" min="0" max="1" step="0.01" value={expenseRate} onChange={e => updateExpenseRate(e.target.value)}/></label></section>
      {showAddForm && <section className="toolbar" style={{ flexWrap: "wrap", alignItems: "end", gap: "10px" }}>
        <label>仕入先<input value={newProduct.supplier} placeholder="仕入先" onChange={e => setNewProduct(p => ({ ...p, supplier: e.target.value }))}/></label>
        <label>商品コード<input value={newProduct.code} placeholder="商品コード" onChange={e => setNewProduct(p => ({ ...p, code: e.target.value }))}/></label>
        <label>商品名<input value={newProduct.name} placeholder="商品名" onChange={e => setNewProduct(p => ({ ...p, name: e.target.value }))}/></label>
        <label>定価<input type="number" value={newProduct.listPrice} placeholder="0" onChange={e => setNewProduct(p => ({ ...p, listPrice: e.target.value }))}/></label>
        <label>販売価格<input type="number" value={newProduct.price} placeholder="0" onChange={e => setNewProduct(p => ({ ...p, price: e.target.value }))}/></label>
        <label>仕入価格<input type="number" value={newProduct.purchaseCost} placeholder="0" onChange={e => setNewProduct(p => ({ ...p, purchaseCost: e.target.value }))}/></label>
        <label>Yahoo!商品コード<input value={newProduct.yahooCode} placeholder="Yahoo!コード" onChange={e => setNewProduct(p => ({ ...p, yahooCode: e.target.value }))}/></label>
        <button className="button primary" onClick={addProduct}>商品を追加</button>
        <button className="button secondary" onClick={() => setShowAddForm(false)}>閉じる</button>
      </section>}
      <div className="table-meta"><div><b>{supplier}</b> の商品 <span>・ {filtered.length.toLocaleString()}件</span></div><div className="table-actions"><details className="column-picker"><summary>列の表示・非表示</summary><div className="column-picker-menu">{tableColumns.map(([key, label]) => <label key={key}><input type="checkbox" checked={showColumn(key)} onChange={e => toggleColumn(key, e.target.checked)}/>{label}</label>)}</div></details><button className="text-button" onClick={() => selectVisible(true)}><Check size={15}/>表示中をすべて選択</button><button className="text-button" onClick={() => selectVisible(false)}><X size={15}/>選択解除</button></div></div>
      <div className="table-wrap"><table><thead><tr><th className="select-col"><input type="checkbox" checked={visible.length > 0 && visible.every(p => p.selected)} onChange={e => selectVisible(e.target.checked)}/></th>{showColumn("supplier") && <th>仕入先</th>}{showColumn("code") && <th>商品コード</th>}{showColumn("name") && <th>商品名</th>}{showColumn("listPrice") && <th>定価</th>}{showColumn("price") && <th>販売価格</th>}{showColumn("purchaseCost") && <th>仕入価格</th>}{showColumn("purchaseExpense") && <th>仕入経費</th>}{showColumn("expense") && <th>経費</th>}{showColumn("shipping") && <th>送料</th>}{showColumn("packing") && <th>梱包費用</th>}{showColumn("profit") && <th>利益</th>}{showColumn("profitRate") && <th>利益率</th>}{showColumn("grossProfit") && <th>粗利</th>}{showColumn("grossProfitRate") && <th>粗利益率</th>}{showColumn("yahooCode") && <th>Yahoo!商品コード</th>}{showColumn("productStatus") && <th>状態</th>}<th></th></tr></thead><tbody>{visible.map(p => <tr key={p.id} className={p.selected ? "selected-row" : ""}><td><input type="checkbox" checked={p.selected} onChange={e => update(p.id, "selected", e.target.checked)}/></td>{showColumn("supplier") && <td><span className="supplier-pill">{p.supplier}</span></td>}{showColumn("code") && <td><EditableValue value={p.code} onChange={v => update(p.id, "code", v)} className="mono"/></td>}{showColumn("name") && <td><input className="inline-input name-input" value={p.name} onChange={e => update(p.id, "name", e.target.value)}/></td>}{showColumn("listPrice") && <td><EditableValue value={p.listPrice} onChange={v => update(p.id, "listPrice", v)}/></td>}{showColumn("price") && <td><EditableValue value={p.price} onChange={v => update(p.id, "price", v)} className="price-input"/></td>}{showColumn("purchaseCost") && <td><EditableValue value={p.purchaseCost} onChange={v => update(p.id, "purchaseCost", v)}/></td>}{showColumn("purchaseExpense") && <td><EditableValue value={p.purchaseExpense} onChange={v => update(p.id, "purchaseExpense", v)}/></td>}{showColumn("expense") && <td><EditableValue value={p.expense} onChange={v => update(p.id, "expense", v)}/></td>}{showColumn("shipping") && <td><EditableValue value={p.shipping} onChange={v => update(p.id, "shipping", v)}/></td>}{showColumn("packing") && <td><EditableValue value={p.packing} onChange={v => update(p.id, "packing", v)}/></td>}{showColumn("profit") && <td><EditableValue value={p.profit} onChange={v => update(p.id, "profit", v)}/></td>}{showColumn("profitRate") && <td><EditableValue value={p.profitRate} onChange={v => update(p.id, "profitRate", v)} className="rate"/></td>}{showColumn("grossProfit") && <td><EditableValue value={p.grossProfit} onChange={v => update(p.id, "grossProfit", v)}/></td>}{showColumn("grossProfitRate") && <td><EditableValue value={p.grossProfitRate} onChange={v => update(p.id, "grossProfitRate", v)} className="rate"/></td>}{showColumn("yahooCode") && <td><input className={`inline-input code-input ${!p.yahooCode ? "empty" : ""}`} value={p.yahooCode} onChange={e => update(p.id, "yahooCode", e.target.value)} placeholder="Yahoo!コードを入力"/></td>}{showColumn("productStatus") && <td>{!p.yahooCode || !p.price ? <span className="status warn">要確認</span> : <span className="status ready">準備OK</span>}</td>}<td><ChevronDown size={16} className="row-more"/></td></tr>)}{!visible.length && <tr><td colSpan={18} className="empty-state">条件に一致する商品がありません。</td></tr>}</tbody></table></div>
      <div className="footer"><span>{filtered.length ? (page - 1) * pageSize + 1 : 0}–{Math.min(page * pageSize, filtered.length)} / {filtered.length.toLocaleString()}件</span><div className="pagination"><button disabled={page === 1} onClick={() => setPage(p => p - 1)}>前へ</button><span>{page} / {pages}</span><button disabled={page === pages} onClick={() => setPage(p => p + 1)}>次へ</button></div></div>
      <div className="csv-note"><div className="note-icon">i</div><div><b>Yahoo! CSVについて</b><p>ヘッダーは code,price の2列です。チェックした商品を価格変更の有無に関係なく出力します。同じ商品にカンマ区切りのYahoo!商品コードがある場合は、コードごとに1行へ分けて出力します。</p></div></div>
    </main>
  </div>;
}
