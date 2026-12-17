import {useMemo,useState} from 'react'
import {utils} from 'xlsx'
import {detect,fields,labels,parseRows,type readPL,type DeliveryItem} from '../lib/packing'

type Props={sheets:ReturnType<typeof readPL>,cancel:()=>void,apply:(items:DeliveryItem[],append:boolean)=>void}
export default function ImportPanel({sheets,cancel,apply}:Props){
  const [index,select]=useState(0)
  const sheet=sheets[index]
  const {rows}=sheet
  const [header,setHeader]=useState(sheet.header)
  const [map,setMap]=useState(sheet.map)
  const {items,invalid,skipped}=useMemo(()=>parseRows(rows,header,map),[rows,header,map])
  const used=map.filter(j=>j>=0)
  const error=used.length!==new Set(used).size?'同一列只能匹配一个字段':map[2]<0 || (map[0]<0 && map[1]<0)?'请匹配数量，以及型号或描述':''
  const style='block w-full truncate rounded border border-slate-300 bg-white p-2 mt-1'
  const summary=(lines:number[])=>lines.slice(0,8).join('、')+(lines.length>8?'…':'')
  return <div className="mb-4 rounded border border-blue-200 bg-slate-50 p-4 text-sm">
    <div className="flex justify-between font-semibold text-[#2B5F8B]">核对导入明细<button onClick={cancel}>取消</button></div>
    <div className="my-3 grid grid-cols-2 gap-3">
      <label>工作表<select className={style} value={index} onChange={e=>{
        const n=+e.target.value
        select(n);setHeader(sheets[n].header);setMap(sheets[n].map)
      }}>{sheets.map((s,i)=><option value={i} key={i}>{s.name}</option>)}</select></label>
      <label>表头行<select className={style} value={header} onChange={e=>{
        const n=+e.target.value
        setHeader(n);setMap(n?detect(rows[n-1]):fields.map((_,j)=>j<rows[0].length?j:-1))
      }}><option value={0}>无表头，按列顺序</option>{rows.slice(0,100).map((r,i)=><option key={i} value={i+1}>{i+1} · {r.filter(Boolean).join(' / ').slice(0,36)}</option>)}</select></label>
      {labels.map((label,i)=><label key={label}>{label}<select className={style} value={map[i]} onChange={e=>setMap(map.map((v,k)=>k===i?+e.target.value:v))}>
        <option value={-1}>不导入</option>{rows[header?header-1:0].map((v,j)=><option key={j} value={j}>{utils.encode_col(j)} · {v.slice(0,32)}</option>)}
      </select></label>)}
    </div>
    {error?<p className="text-red-700">{error}</p>:<>
      <p>有效 {items.length} 行 · 数量 {items.reduce((s,r)=>s+Number(r.quantity),0)} · 最多预览 5 行</p>
      <table className="my-2 w-full table-fixed bg-white text-left text-xs [overflow-wrap:anywhere]"><thead><tr>{labels.map(l=><th className="p-1" key={l}>{l}</th>)}</tr></thead>
      <tbody>{items.slice(0,5).map((r,i)=><tr key={i}>{fields.map(k=><td className="border-t p-1" key={k}>{r[k]||'—'}</td>)}</tr>)}</tbody></table>
      {!!skipped.length && <p>已跳过汇总或重复表头行 {summary(skipped)}</p>}
      {!!invalid.length && <p className="text-amber-800">第 {summary(invalid)} 行等共 {invalid.length} 行未计入。请检查型号或描述是否为空、数量是否为正数。</p>}
      {!items.length && <p>暂无有效明细，请检查列匹配或填写模板后重新上传。</p>}
      {!!items.length && <div className="mt-3 flex gap-3">{[false,true].map(append=><button key={String(append)} className="rounded bg-[#2B5F8B] px-3 py-2 text-white" onClick={()=>{
        if(!invalid.length || confirm('将忽略 '+invalid.length+' 行异常数据，继续导入有效行？')) apply(items,append)
      }}>{append?'追加':'替换'}明细（{items.length} 行）</button>)}</div>}
    </>}
  </div>
}
