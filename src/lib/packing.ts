import * as XLSX from 'xlsx'

export const fields = ['model','description','quantity','serialNumber','remarks'] as const
export type DeliveryItem = Record<typeof fields[number], string>
export const labels = ['型号','描述','数量','序列号','备注']
const aliases = [
  ['型号','规格型号','产品型号','物料编码','料号','货号','model','modelno','modelnumber','partno','partnumber','pn','itemnumber','itemno','sku','productcode'],
  ['描述','产品描述','品名','产品名称','名称','货物名称','物料名称','description','descriptionofgoods','itemdescription','productname','name','commodity'],
  ['数量','总数量','发货数量','到货数量','实发数量','quantity','qty','totalqty','totalquantity','qtypcs','quantitypcs','amount'],
  ['序列号','设备序列号','机身号','serialnumber','serialno','serialnumbers','serial','sn'],
  ['备注','说明','remark','remarks','note','notes','comment','comments']
]
const norm = (s:string) => s.toLowerCase().replace(/[\s.()（）_\/：:#-]/g,'')
export function detect(row:string[]) {
  const names = row.map(norm)
  return aliases.map(options => {
    const exact = names.findIndex(n=>options.includes(n))
    if(exact !== -1) return exact
    return names.findIndex(n=>options.some(a=>/[\u4e00-\u9fff]/.test(a) && (n.startsWith(a)||n.endsWith(a))))
  })
}

export function readPL(fileName:string, buffer:ArrayBuffer) {
  let input:ArrayBuffer|string = buffer
  if(!/\.xlsx?$/i.test(fileName)){
    try { input = new TextDecoder('utf-8',{fatal:true}).decode(buffer) }
    catch { input = new TextDecoder('gb18030').decode(buffer) }
  }
  const book = XLSX.read(input,{type:typeof input==='string'?'string':'array',raw:true})
  const sheets = book.SheetNames.map(name=>{
    const sheet=book.Sheets[name]
    const range=XLSX.utils.decode_range(sheet['!ref'] || 'A1')
    range.s={r:0,c:0}
    if((range.e.r+1)*(range.e.c+1)>2000000) throw Error('请删除多余空白行列，或使用模板导入。')
    const rows=XLSX.utils.sheet_to_json<unknown[]>(sheet,{header:1,defval:'',raw:false,range,blankrows:true})
      .map(row=>row.map(v=>String(v??'').trim()))
    let score=0, header=0
    rows.slice(0,100).forEach((row,i)=>{
      const map=detect(row)
      const hits=map.filter(v=>v>=0).length
      const rank=hits+(map[2]>=0?2:0)
      if(hits>=2 && rank>score){score=rank; header=i+1}
    })
    return {name,rows,score,header,map:header?detect(rows[header-1]):fields.map((_,i)=>i<rows[0].length?i:-1)}
  }).filter(s=>s.rows.some(row=>row.some(Boolean)))
  if(!sheets.length) throw Error('工作簿为空，请先填写明细。')
  return sheets.sort((a,b)=>b.score-a.score)
}

export function parseRows(rows:string[][],header:number,map:number[]){
  const items:DeliveryItem[]=[]
  const invalid:number[]=[], skipped:number[]=[]
  rows.forEach((row,i)=>{
    if(i<header || !row.some(Boolean)) return
    const [model,description,qty,serialNumber,remarks]=map.map(j=>row[j]||'')
    if([row.find(Boolean),model,description].some(v=>/^(?:小计|总计|合计|subtotal|grand total|total)\s*[:：]?$/i.test(v||'')) ||
      (header && map.every(j=>j<0 || row[j]===rows[header-1][j]))){
      skipped.push(i+1)
      return
    }
    const quantity=/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(qty)?qty.replace(/,/g,''):qty
    if(!(model||description)||!/^\d*\.?\d+$/.test(quantity)||!(Number(quantity)>0 && Number.isFinite(Number(quantity)))){
      invalid.push(i+1)
      return
    }
    items.push({model,description,quantity,serialNumber,remarks})
  })
  return {items,invalid,skipped}
}
