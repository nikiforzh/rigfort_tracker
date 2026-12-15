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
async function downloadReport(rows,month){
 if(!rows.length)throw Error('За этот месяц нет смен.')
 if(!window.ExcelJS)throw Error('Не удалось загрузить Excel. Обновите страницу.')
 const book=new ExcelJS.Workbook()
 function sheet(name,headers){
  const s=book.addWorksheet(name,{views:[{state:'frozen',ySplit:1}]})
  s.columns=headers.map((header,i)=>({header,width:i===0?28:18}))
  s.getRow(1).eachCell(c=>{
   c.font={bold:true,color:{argb:'FFFFFFFF'}}
   c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF754330'}}
  })
  return s
 }
 const totals=sheet('Сводка',['Сотрудник','Месяц','Смены','Часы'])
 const details=sheet('Детализация',['Сотрудник','Дата','Начало','Конец','Часы'])
 for(const [id,name] of Object.entries(people)){
  const shifts=rows.filter(r=>r.uid==id).sort((a,b)=>a.day.localeCompare(b.day))
  totals.addRow([name,month,shifts.length,shifts.reduce((sum,r)=>sum+Math.round(r.hours*60),0)/60])
  for(const r of shifts)details.addRow([name,r.day,r.start,r.end,r.hours])
 }
 totals.getColumn(4).numFmt=details.getColumn(5).numFmt='0.00'
 const blob=new Blob([await book.xlsx.writeBuffer()],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
 const a=document.createElement('a')
 a.href=URL.createObjectURL(blob);a.download='demo-'+month+'.xlsx';document.body.append(a);a.click();a.remove()
 setTimeout(()=>URL.revokeObjectURL(a.href),60000)
 toast('Файл готов. Если загрузка недоступна, откройте тест в браузере.')
}
async function demoRequest(action,body){
 const month=body.month||data?.month||today.slice(0,7)
 const admin=$('#role').value==='team'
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
