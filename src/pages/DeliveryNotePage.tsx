import { ChangeEvent, useMemo, useState } from "react";
import { FileSpreadsheet, FolderOpen, Plus, Printer, RotateCcw, Save, Trash2, Upload, WandSparkles } from "lucide-react";
import { readPL, labels, type DeliveryItem } from "../lib/packing";
import ImportPanel from "../components/ImportPanel";
import template from "../template.xlsx?url&inline";
import logo from "../logo_optimized.png?inline";
import sigDefault from "../signatures/sig_default_optimized.jpg?inline";
import sigHandwritten from "../signatures/sig_handwritten.png?inline";

const SIGNATURES = {
  sig_default: { label: "默认签名", src: sigDefault },
  sig_handwritten: { label: "孟令敏", src: sigHandwritten },
} as const;

const DRAFTS_KEY = "delivery-note-drafts-v1";

const defaults = { title: 24, body: 14, table: 14, widths: [7,19,29,11,18,16] }
type Layout = typeof defaults

type DeliveryData = {
  layout: Layout;
  projectName: string;
  projectCode: string;
  country: string;
  city: string;
  address: string;
  arrivalDate: string;
  showPoContract: boolean;
  poContract: string;
  showSerialNumbers: boolean;
  deliveredSignature: string;
  notes: string;
  items: DeliveryItem[];
};

const emptyItem = (): DeliveryItem => ({ model: "", description: "", quantity: "", serialNumber: "", remarks: "" });

const initialData: DeliveryData = {
  layout: defaults,
  projectName: "",
  projectCode: "",
  country: "",
  city: "",
  address: "",
  arrivalDate: new Date().toISOString().slice(0, 10),
  showPoContract: false,
  poContract: "",
  showSerialNumbers: false,
  deliveredSignature: "",
  notes: "",
  items: [emptyItem()],
};

const inputClass = "w-full rounded border border-[#cbd8e5] bg-white px-3 py-2.5 text-[15px] text-[#1a2e3d] outline-none transition focus:border-[#2B5F8B] focus:ring-2 focus:ring-[#2B5F8B]/10";
const labelClass = "mb-1.5 block text-[13px] font-semibold uppercase tracking-wide text-[#536b80]";

function formatArrivalDate(value: string) {
  if (!value) return "—";
  return new Date(`${value}T00:00:00`).toLocaleDateString("zh-CN");
}

type SavedDraft = { id: string; name: string; savedAt: string; data: DeliveryData };

function loadDrafts(): SavedDraft[] {
  try {
    const saved = JSON.parse(localStorage.getItem(DRAFTS_KEY) || "[]");
    return Array.isArray(saved) ? saved : [];
  } catch {
    return [];
  }
}

function DeliveryNotePage() {
  const [data, setData] = useState<DeliveryData>(initialData);
  const [mode, setMode] = useState<"form" | "preview">("form");
  const [uploadNotice, setUploadNotice] = useState("支持 .xlsx / .xls / .csv / .tsv / .txt packing list");
  const [pending, setPending] = useState<ReturnType<typeof readPL> | null>(null);
  const [drafts, setDrafts] = useState<SavedDraft[]>(loadDrafts);
  const [showDrafts, setShowDrafts] = useState(false);

  const totalQuantity = useMemo(
    () => data.items.reduce((sum, item) => sum + (Number(item.quantity) || 0), 0),
    [data.items],
  );

  function setField<K extends keyof DeliveryData>(field: K, value: DeliveryData[K]) {
    setData((current) => ({ ...current, [field]: value }));
  }

  function updateItem(index: number, field: keyof DeliveryItem, value: string) {
    setData((current) => ({
      ...current,
      items: current.items.map((item, itemIndex) => itemIndex === index ? { ...item, [field]: value } : item),
    }));
  }

  function addItem() {
    setData((current) => ({ ...current, items: [...current.items, emptyItem()] }));
  }

  function removeItem(index: number) {
    setData((current) => ({ ...current, items: current.items.length === 1 ? [emptyItem()] : current.items.filter((_, itemIndex) => itemIndex !== index) }));
  }

  async function handlePackingList(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    event.target.value = "";
    setPending(null);
    try {
      const sheets = readPL(file.name, await file.arrayBuffer());
      setPending(sheets);
      setUploadNotice(file.name + " · 请核对后导入，当前明细尚未更改");
    } catch (error) {
      setUploadNotice("读取失败，请检查文件或使用模板。" + (error instanceof Error ? error.message : ""));
    }
  }

  function importItems(items: DeliveryItem[], append: boolean) {
    setData(current => ({
      ...current,
      items: append ? [...current.items.filter(row=>Object.values(row).some(Boolean)),...items] : items,
      showSerialNumbers: current.showSerialNumbers || items.some(row=>row.serialNumber),
    }));
    setPending(null);
    setUploadNotice("已导入 " + items.length + " 行明细，可继续手动校对");
  }

  function reset() {
    if (window.confirm("确认清空当前到货签收单？")) {
      setPending(null); setData({ ...initialData, arrivalDate: new Date().toISOString().slice(0, 10) });
      setUploadNotice("支持 .xlsx / .xls / .csv / .tsv / .txt packing list");
      setMode("form");
    }
  }

  function saveDraft() {
    const name = window.prompt("请输入草稿名称", `Delivery Note ${new Date().toLocaleDateString("zh-CN")}`);
    if (!name?.trim()) return;
    const draft: SavedDraft = { id: `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`, name: name.trim(), savedAt: new Date().toISOString(), data };
    const next = [draft, ...drafts].slice(0, 20);
    localStorage.setItem(DRAFTS_KEY, JSON.stringify(next));
    setDrafts(next);
    setShowDrafts(true);
    setUploadNotice(`已保存草稿：${draft.name}`);
  }

  function loadDraft(draft: SavedDraft) {
    setPending(null); setData({ ...initialData, ...draft.data });
    setMode("form");
    setShowDrafts(false);
    setUploadNotice(`已加载草稿：${draft.name}`);
  }

  function deleteDraft(id: string) {
    if (!window.confirm("确认删除这份草稿？")) return;
    const next = drafts.filter((draft) => draft.id !== id);
    localStorage.setItem(DRAFTS_KEY, JSON.stringify(next));
    setDrafts(next);
  }

  return (
    <main className="min-h-screen bg-[#f2f6fa] text-[#1a2e3d]">
      <header className="no-print sticky top-0 z-20 border-b border-[#d8e2ec] bg-white/95 backdrop-blur">
        <div className="mx-auto flex max-w-[1180px] items-center justify-between px-5 py-3">
          <div className="flex items-center gap-3">
            <img src={logo} alt="Enrigin" className="h-9 w-auto" />
            <div>
              <div className="text-lg font-bold tracking-tight text-[#1d425f]">Delivery Note</div>
              <div className="text-xs text-[#7890a4]">到货签收单生成系统</div>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={() => setMode("form")} className={`rounded px-3 py-2 text-sm ${mode === "form" ? "bg-[#2B5F8B] text-white" : "text-[#2B5F8B] hover:bg-[#edf3f9]"}`}>填写 / Form</button>
            <button onClick={() => setMode("preview")} className={`rounded px-3 py-2 text-sm ${mode === "preview" ? "bg-[#2B5F8B] text-white" : "text-[#2B5F8B] hover:bg-[#edf3f9]"}`}>预览 / Preview</button>
            <button onClick={saveDraft} className="rounded px-3 py-2 text-sm text-[#2B5F8B] hover:bg-[#edf3f9]"><Save size={15} className="mr-1 inline" />保存草稿</button>
            <div className="relative">
              <button onClick={() => setShowDrafts((current) => !current)} className="rounded px-3 py-2 text-sm text-[#2B5F8B] hover:bg-[#edf3f9]"><FolderOpen size={15} className="mr-1 inline" />草稿 ({drafts.length})</button>
              {showDrafts && <div className="absolute right-0 top-full z-30 mt-2 w-80 rounded-lg border border-[#d8e2ec] bg-white p-3 shadow-lg">
                <div className="mb-2 text-xs font-bold uppercase tracking-wide text-[#536b80]">已保存草稿</div>
                {drafts.length === 0 ? <div className="py-3 text-sm text-[#7890a4]">暂无草稿</div> : drafts.map((draft) => <div key={draft.id} className="flex items-center justify-between gap-3 border-t border-[#eef2f5] py-2"><div className="min-w-0"><div className="truncate text-sm font-medium text-[#1a2e3d]">{draft.name}</div><div className="text-xs text-[#7890a4]">{new Date(draft.savedAt).toLocaleString("zh-CN")}</div></div><div className="flex shrink-0 gap-1"><button onClick={() => loadDraft(draft)} className="rounded bg-[#edf3f9] px-2 py-1 text-xs text-[#2B5F8B]">加载</button><button onClick={() => deleteDraft(draft.id)} className="rounded px-2 py-1 text-xs text-[#a36b6b] hover:bg-[#fff4f4]">删除</button></div></div>)}
              </div>}
            </div>
            <button onClick={reset} className="rounded px-3 py-2 text-sm text-[#667d91] hover:bg-[#f3f6f8]"><RotateCcw size={15} className="mr-1 inline" />重置</button>
          </div>
        </div>
      </header>

      {mode === "form" ? (
        <section className="mx-auto max-w-[1180px] px-5 py-8">
          <div className="mb-7 rounded-lg bg-[#2B5F8B] px-6 py-5 text-white shadow-sm">
            <div className="flex items-start justify-between gap-4">
              <div>
                <div className="text-xl font-semibold">到货签收单 / Delivery Note</div>
                <p className="mt-1 text-sm text-blue-100">上传 packing list 自动识别明细，也可以逐行添加和校对。</p>
              </div>
              <FileSpreadsheet className="mt-1 opacity-70" size={28} />
            </div>
          </div>

          <div className="grid gap-6 lg:grid-cols-[1fr_1.3fr]">
            <section className="rounded-lg border border-[#d8e2ec] bg-white p-6 shadow-sm">
              <h2 className="mb-5 border-b border-[#e0e8ef] pb-3 text-sm font-bold uppercase tracking-wider text-[#2B5F8B]">基础信息 / Basic Information</h2>
              <div className="space-y-4">
                <Field label="项目名称 / Project Name"><input className={inputClass} value={data.projectName} onChange={(e) => setField("projectName", e.target.value)} placeholder="请输入项目名称" /></Field>
                <Field label="项目编号 / Project Code"><input className={inputClass} value={data.projectCode} onChange={(e) => setField("projectCode", e.target.value)} placeholder="例如：DN-BJ-20260917-01" /></Field>
                <div className="grid gap-4 sm:grid-cols-2">
                  <Field label="国家 / Country"><input className={inputClass} value={data.country} onChange={(e) => setField("country", e.target.value)} placeholder="请输入国家" /></Field>
                  <Field label="城市 / City"><input className={inputClass} value={data.city} onChange={(e) => setField("city", e.target.value)} placeholder="请输入城市" /></Field>
                </div>
                <Field label="地址 / Delivery Address"><textarea className={`${inputClass} resize-none`} rows={2} value={data.address} onChange={(e) => setField("address", e.target.value)} placeholder="请输入到货地址" /></Field>
                <Field label="到货日期 / Arrival Date"><input type="date" className={inputClass} value={data.arrivalDate} onChange={(e) => setField("arrivalDate", e.target.value)} /></Field>
                <div>
                  <label className="flex cursor-pointer items-center gap-2 text-sm font-medium text-[#536b80]"><input type="checkbox" checked={data.showPoContract} onChange={(e) => setField("showPoContract", e.target.checked)} className="accent-[#2B5F8B]" />显示 PO / Contract No. / PO或合同号</label>
                  {data.showPoContract && <input className={`${inputClass} mt-2`} value={data.poContract} onChange={(e) => setField("poContract", e.target.value)} placeholder="请输入 PO 或合同号" />}
                </div>
                <Field label="备注 / Notes"><textarea className={`${inputClass} resize-none`} rows={3} value={data.notes} onChange={(e) => setField("notes", e.target.value)} placeholder="其他需要说明的信息" /></Field>
                <div className="border-t border-[#e0e8ef] pt-4">
                  <div className={labelClass}>Delivered Signature / Delivered 签名</div>
                  <div className="space-y-2 text-sm text-[#536b80]">
                    <label className="flex cursor-pointer items-center gap-2"><input type="radio" name="deliveredSignature" checked={data.deliveredSignature === ""} onChange={() => setField("deliveredSignature", "")} className="accent-[#2B5F8B]" />无签名</label>
                    {Object.entries(SIGNATURES).map(([key, signature]) => <label key={key} className="flex cursor-pointer items-center gap-2"><input type="radio" name="deliveredSignature" checked={data.deliveredSignature === key} onChange={() => setField("deliveredSignature", key)} className="accent-[#2B5F8B]" /><span>{signature.label}</span><img src={signature.src} alt={signature.label} className="h-7 max-w-[100px] object-contain" /></label>)}
                  </div>
                </div>
              </div>
            </section>

            <section className="rounded-lg border border-[#d8e2ec] bg-white p-6 shadow-sm">
              <div className="mb-5 flex items-start justify-between gap-3 border-b border-[#e0e8ef] pb-3">
                <div>
                  <h2 className="text-sm font-bold uppercase tracking-wider text-[#2B5F8B]">到货明细 / Delivery Items</h2>
                  <p className="mt-1 text-xs text-[#7890a4]"><a href={template} download="PL模板.xlsx" className="font-semibold text-[#2B5F8B] underline underline-offset-4">下载 PL 模板（Excel）</a> · 填写后上传</p>
                </div>
                <label className="inline-flex cursor-pointer items-center gap-2 rounded border border-[#b8ccdd] bg-[#f4f8fb] px-3 py-2 text-sm font-medium text-[#2B5F8B] hover:bg-[#eaf2f8]">
                  <Upload size={16} /> 上传 Packing List
                  <input type="file" className="hidden" accept=".xlsx,.xls,.csv,.tsv,.txt" onChange={handlePackingList} />
                </label>
              </div>
              <div className="mb-4 flex items-center gap-2 rounded border border-dashed border-[#b8ccdd] bg-[#f7fafc] px-3 py-2 text-xs text-[#59738a]"><WandSparkles size={15} className="text-[#2B5F8B]" />{uploadNotice}</div>
              {pending && <ImportPanel key={uploadNotice} sheets={pending} apply={importItems} cancel={()=>{setPending(null); setUploadNotice("已取消，明细未更改")}} />}
              <div className="space-y-3">
                {data.items.map((item, index) => (
                  <div key={index} className="rounded border border-[#e0e8ef] bg-[#fbfdff] p-3">
                    <div className="mb-2 flex items-center justify-between text-xs font-semibold text-[#6b8296]">ITEM {String(index + 1).padStart(2, "0")} <button onClick={() => removeItem(index)} className="text-[#a36b6b] hover:text-red-600" aria-label={`删除第${index + 1}行`}><Trash2 size={15} /></button></div>
                    <div className="grid gap-2 sm:grid-cols-2">
                      <input className={inputClass} value={item.model} onChange={(e) => updateItem(index, "model", e.target.value)} placeholder="型号 / Model" />
                      <input className={inputClass} value={item.description} onChange={(e) => updateItem(index, "description", e.target.value)} placeholder="描述 / Description" />
                      <input className={inputClass} value={item.quantity} onChange={(e) => updateItem(index, "quantity", e.target.value)} placeholder="数量 / Qty" inputMode="numeric" />
                      {data.showSerialNumbers && <input className={inputClass} value={item.serialNumber} onChange={(e) => updateItem(index, "serialNumber", e.target.value)} placeholder="序列号 / Serial No." />}
                      <input className={`${inputClass} sm:col-span-2`} value={item.remarks} onChange={(e) => updateItem(index, "remarks", e.target.value)} placeholder="备注 / Remarks" />
                    </div>
                  </div>
                ))}
              </div>
              <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
                <button onClick={addItem} className="rounded border border-[#2B5F8B] px-3 py-2 text-sm font-medium text-[#2B5F8B] hover:bg-[#edf3f9]"><Plus size={15} className="mr-1 inline" />添加一行</button>
                <div className="flex items-center gap-4"><label className="flex cursor-pointer items-center gap-2 text-sm font-medium text-[#536b80]"><input type="checkbox" checked={data.showSerialNumbers} onChange={(e) => setField("showSerialNumbers", e.target.checked)} className="accent-[#2B5F8B]" />显示序列号列</label><span className="text-sm text-[#6b8296]">合计数量：<strong className="text-[#2B5F8B]">{totalQuantity || "—"}</strong></span></div>
              </div>
            </section>
          </div>

          <div className="mt-6 flex justify-end">
            <button onClick={() => setMode("preview")} className="rounded bg-[#2B5F8B] px-6 py-3 text-sm font-semibold text-white shadow-sm hover:bg-[#1e4a6e]">生成预览 / Preview Delivery Note →</button>
          </div>
        </section>
      ) : (
        <Preview data={data} change={layout=>setField("layout",layout)} onBack={() => setMode("form")} />
      )}
    </main>
  );
}

function Field({ label, children }: { label: string; children: React.ReactNode }) {
  return <div><label className={labelClass}>{label}</label>{children}</div>;
}

function Preview({ data, change, onBack }: { data: DeliveryData; change:(layout:Layout)=>void; onBack: () => void }) {
  const layout=data.layout;
  const columns=["序号",...labels].map((label,i)=>({label,i,width:layout.widths[i]}))
    .filter(c=>c.i!==4 || data.showSerialNumbers);
  const total=columns.reduce((sum,c)=>sum+c.width,0);
  const sizes = [["title","标题",18,32],["body","正文",10,20],["table","明细表",9,20]] as const;
  return (
    <section className="print-shell px-5 py-8">
      <div className="no-print mx-auto mb-4 flex max-w-[900px] justify-between">
        <button onClick={onBack} className="rounded border border-[#b8ccdd] bg-white px-4 py-2 text-sm text-[#2B5F8B]">← 返回修改</button>
        <button onClick={() => window.print()} className="rounded bg-[#2B5F8B] px-4 py-2 text-sm font-semibold text-white"><Printer size={15} className="mr-1 inline" />打印 / 保存 PDF</button>
      </div>
      <details open className="no-print mx-auto mb-4 max-w-[900px] rounded-lg border border-[#d8e2ec] bg-white p-4 text-sm text-[#2B5F8B]">
        <summary className="cursor-pointer font-semibold">字号与列宽</summary>
        <div className="my-3 grid gap-4 sm:grid-cols-3">
          {sizes.map(([key,label,min,max])=><label key={key}>{label} · {layout[key]} px
            <input className="block w-full accent-[#2B5F8B]" type="range" min={min} max={max} value={layout[key]} onChange={e=>change({...layout,[key]:+e.target.value})}/>
          </label>)}
        </div>
        <div className="grid grid-cols-3 gap-4 border-t pt-3 sm:flex">
          {columns.map(({i,label,width})=><label className="min-w-0 flex-1" key={i}>{label} · {(width/total*100).toFixed(1)}%
            <input className="block w-full accent-[#2B5F8B]" type="range" min={i===0?5:8} max={i===0?18:60} value={width}
              onChange={e=>change({...layout,widths:layout.widths.map((w,j)=>i===j?+e.target.value:w)})}/>
          </label>)}
        </div>
        <div className="mt-3 flex justify-between text-xs"><span className="text-slate-500">其他列按比例调整，打印和保存草稿时保留设置。</span><button onClick={()=>change(defaults)}>恢复默认排版</button></div>
      </details>
      <article style={{fontSize:layout.body}} className="delivery print-page mx-auto min-h-[1120px] max-w-[900px] border border-[#d7e1ea] bg-white px-10 py-9 shadow-lg">
        <div className="grid grid-cols-[1fr_auto_1fr] gap-2 items-center border-b-2 border-[#2B5F8B] pb-5">
          <img src={logo} alt="Enrigin" className="h-12 max-w-full object-contain" />
          <div style={{fontSize:layout.title}} className="text-center font-extrabold tracking-[0.12em] text-[#1d425f]">DELIVERY NOTE</div>
          <div className="text-right text-sm text-[#536b80]"><div>Project Code / 项目编号</div><strong className="text-base text-[#1a2e3d]">{data.projectCode || "—"}</strong></div>
        </div>
        <div className="mt-6 grid grid-cols-2 gap-x-8 gap-y-3 text-sm">
          <Info label="Project Name / 项目名称" value={data.projectName} /><Info label="Arrival Date / 到货日期" value={formatArrivalDate(data.arrivalDate)} />
          <Info label="Country / 国家" value={data.country} /><Info label="City / 城市" value={data.city} />
          <Info label="Delivery Address / 地址" value={data.address} wide />
          {data.showPoContract && <Info label="PO / Contract No. / PO或合同号" value={data.poContract || "—"} wide />}
        </div>
        <div className="mt-7"><div className="mb-2 text-sm font-bold uppercase tracking-wider text-[#2B5F8B]">Item Details / 到货明细</div><table style={{fontSize:layout.table}} className="w-full table-fixed border-collapse"><colgroup>{columns.map(c=><col key={c.i} style={{width:c.width/total*100+"%"}}/>)}</colgroup><thead><tr className="bg-[#edf3f9] text-left text-[#284c68]"><th className="border border-[#c8d9e8] px-3 py-2">No.</th><th className="border border-[#c8d9e8] px-3 py-2">Model / 型号</th><th className="border border-[#c8d9e8] px-3 py-2">Description / 描述</th><th className="border border-[#c8d9e8] px-3 py-2">Qty / 数量</th>{data.showSerialNumbers && <th className="border border-[#c8d9e8] px-3 py-2">Serial No. / 序列号</th>}<th className="border border-[#c8d9e8] px-3 py-2">Remarks / 备注</th></tr></thead><tbody>{data.items.map((item, index) => <tr key={index}><td className="border border-[#c8d9e8] px-3 py-2 text-center">{index + 1}</td><td className="border border-[#c8d9e8] px-3 py-2">{item.model || "—"}</td><td className="border border-[#c8d9e8] px-3 py-2">{item.description || "—"}</td><td className="border border-[#c8d9e8] px-3 py-2 text-center">{item.quantity || "—"}</td>{data.showSerialNumbers && <td className="border border-[#c8d9e8] px-3 py-2">{item.serialNumber || "—"}</td>}<td className="border border-[#c8d9e8] px-3 py-2">{item.remarks || "—"}</td></tr>)}</tbody></table></div>
        {data.notes && <div className="mt-5 rounded border border-[#d8e2ec] bg-[#f8fbfd] p-3 text-sm"><strong>Notes / 备注：</strong>{data.notes}</div>}
        <div className="break-inside-avoid mt-12 grid grid-cols-2 gap-12"><SignBox title="Delivered Above In Good Condition" sigSrc={data.deliveredSignature ? SIGNATURES[data.deliveredSignature as keyof typeof SIGNATURES]?.src : undefined} /><SignBox title="Received Above In Good Condition" /></div>
        <div className="mt-10 border-t border-[#d8e2ec] pt-3 text-center text-xs text-[#8aa0b3]">ENRIGIN LIMITED 英源國際有限公司 · Delivery Note</div>
      </article>
    </section>
  );
}

function Info({ label, value, wide }: { label: string; value: string; wide?: boolean }) {
  return <div className={wide ? "col-span-2" : ""}><div className="text-xs font-semibold uppercase tracking-wide text-[#7890a4]">{label}</div><div className="mt-1 min-h-6 border-b border-[#c8d9e8] pb-1 text-[#1a2e3d]">{value || "—"}</div></div>;
}

function SignBox({ title, sigSrc }: { title: string; sigSrc?: string }) {
  return <div className="min-h-32 border border-[#c8d9e8] p-4"><div className="text-sm font-semibold text-[#284c68]">{title}</div>{sigSrc && <img src={sigSrc} alt="Delivered signature" className="mx-auto mt-2 h-16 w-auto object-contain" />}<div className={`${sigSrc ? "mt-4" : "mt-16"} border-t border-[#8da4b7] pt-2 text-xs text-[#7890a4]`}>Signature & Stamp / 签字盖章</div></div>;
}

export default DeliveryNotePage;
