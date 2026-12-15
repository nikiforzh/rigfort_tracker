const people={1:'Анна Смирнова',2:'Михаил Орлов',3:'Вера Белова'}
const storageKey='rigfort.preview.1'
const today=new Date(Date.now()+10800000).toISOString().slice(0,10)
let state={enabled:true,morning:'09:00',evening:'18:00',edits:{}}
try{
 const saved=JSON.parse(localStorage.getItem(storageKey))
 if(saved?.edits) state=saved
}catch{}
function saveState(next){
 try{localStorage.setItem(storageKey,JSON.stringify(next))}
 catch{document.querySelector('#persistence').textContent='Изменения доступны до закрытия страницы.'}
 state=next
}
function samples(month){
 const items=new Map()
 for(let n=0;n<75;n++){
  const date=new Date(today+'T12:00Z')
  date.setUTCDate(date.getUTCDate()-n)
  const day=date.toISOString().slice(0,10)
  if(!day.startsWith(month)||(n&&[0,6].includes(date.getUTCDay())))continue
  for(const uid of [1,2,3]){
   const start=(8+(uid+n)%2).toString().padStart(2,'0')+':'+['00','15','30'][n%3]
   const end=!n&&uid===1?null:'17:'+['00','15','30','45'][(uid+n)%4]
   items.set(uid+'/'+day,{uid,day,start,end,status:end?'closed':'open'})
  }
 }
 for(const [key,r] of Object.entries(state.edits))if(r.day.startsWith(month))items.set(key,r)
 const minutes=t=>Number(t.slice(0,2))*60+Number(t.slice(-2))
 return Array.from(items.values(),r=>({...r,hours:r.start&&r.end?(minutes(r.end)-minutes(r.start))/60:null}))
}
function monthName(month){
 const [year,num]=month.split('-')
 const name=new Date(+year,+num-1,1).toLocaleDateString('ru-RU',{month:'long'})
 return name[0].toUpperCase()+name.slice(1)+' '+year
}

// Transfer only synthetic person numbers and shift times to the browser.
// The fragment is local to the browser and is not included in the HTTP request.
function exportLink(rows,month){
 const clock=t=>t?t.replace(':',''):'----'
 const records=rows.map(r=>String(r.uid)+r.day.slice(-2)+clock(r.start)+clock(r.end)).join('')
 return new URL('./export.html#'+month+'_'+records,location.href).href
}
function parseExport(hash){
 const [,month,records]=/^#(\d{4}-(?:0[1-9]|1[012]))_([0-9-]+)$/.exec(hash)||[]
 if(!month||records.length%11||records.length>93*11)throw Error('Не удалось прочитать смены. Повторите выгрузку из табеля.')
 const minutes=t=>Number(t.slice(0,2))*60+Number(t.slice(-2))
 const clock=t=>{
  if(t==='----')return null
  if(!/^(?:[01]\d|2[0-3])[0-5]\d$/.test(t))throw Error('Некорректное время')
  return t.slice(0,2)+':'+t.slice(2)
 }
 const rows=records.match(/.{11}/g).map(s=>{
  const uid=Number(s[0]),day=month+'-'+s.slice(1,3)
  if(!people[uid]||new Date(day+'T00:00Z').toISOString().slice(0,10)!==day)throw Error('Некорректная смена')
  const start=clock(s.slice(3,7)),end=clock(s.slice(7))
  return {uid,day,start,end,hours:start&&end?(minutes(end)-minutes(start))/60:null}
 })
 return {month,rows}
}
async function downloadReport(rows,month){
 if(!rows.length)throw Error('За этот месяц нет смен.')
 const tg=window.Telegram?.WebApp
 if(tg?.initData && tg.openLink){
  tg.openLink(exportLink(rows,month))
  return
 }
 if(!window.ExcelJS)throw Error('Не удалось загрузить Excel. Обновите страницу.')
 const book=new ExcelJS.Workbook()
 const period=monthName(month)
 book.title='Табель — '+period
 book.creator='Rigfort Tracker'
 function sheet(name,headers){
  const s=book.addWorksheet(name,{views:[{state:'frozen',ySplit:2,showGridLines:false}]})
  s.columns=headers.map((_,i)=>({width:i===0?29:19}))
  s.mergeCells(1,1,1,headers.length)
  s.getCell('A1').value=name+'  ·  '+period
  s.addRow(headers)
  return s
 }
 const totals=sheet('Сводка',['Сотрудник','Месяц','Смены','Часы'])
 const details=sheet('Детализация',['Сотрудник','Дата','Начало','Конец','Часы'])
 for(const [id,name] of Object.entries(people)){
  const shifts=rows.filter(r=>r.uid==id).sort((a,b)=>a.day.localeCompare(b.day))
  totals.addRow([name,period,shifts.length,shifts.reduce((sum,r)=>sum+Math.round(r.hours*60),0)/60])
  for(const r of shifts)details.addRow([name,r.day.split('-').reverse().join('.'),r.start||'—',r.end||'—',r.hours??'—'])
 }
 for(const s of [totals,details]){
  s.eachRow((row,n)=>{
   row.height=n===1?32:22
   row.eachCell(c=>{
    c.font={name:'Calibri',size:n===1?15:11,bold:n<=2,color:{argb:'FF292521'}}
    c.fill={type:'pattern',pattern:'solid',fgColor:{argb:n===1?'FFF5D6C6':n===2?'FFF2EFEB':'FFFFFFFF'}}
    c.alignment={vertical:'middle',horizontal:'left',indent:1}
    if(n>2&&c.col===s.columnCount)c.numFmt='0.00'
   })
  })
 }
 const blob=new Blob([await book.xlsx.writeBuffer()],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
 const a=document.createElement('a')
 a.href=URL.createObjectURL(blob);a.download=book.title+'.xlsx';document.body.append(a);a.click();a.remove()
 setTimeout(()=>URL.revokeObjectURL(a.href),60000)
 if(typeof toast==='function')toast(a.download)
}
async function demoRequest(action,body){
 const month=body.month||data?.month||today.slice(0,7)
 const admin=true // The public demo uses synthetic shifts only.
 if(action==='shift'){
  if(!admin||!people[body.uid]||!body.day.startsWith(month))throw Error('Проверьте сотрудника и дату.')
  if(body.start&&body.end&&body.end<=body.start)throw Error('Конец смены должен быть позже начала.')
  const r={...body,uid:Number(body.uid),status:'edited_by_accountant'}
  saveState({...state,edits:{...state.edits,[r.uid+'/'+r.day]:r}})
 }
 if(action==='settings')saveState({...state,...body})
 const rows=samples(month)
 if(action==='excel'&&admin)return downloadReport(rows,month)
 return {today,month,demo:true,uid:1,admin,users:admin?people:{1:people[1]},timezone:'Europe/Moscow',
  enabled:state.enabled,morning:state.morning,evening:state.evening,rows:admin?rows:rows.filter(r=>r.uid===1)}
}
