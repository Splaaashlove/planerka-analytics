const roster=[];let resultData=null;
const $=s=>document.querySelector(s), $all=s=>[...document.querySelectorAll(s)];
const storesFile=$('#stores'),employeesFile=$('#employees');
function refresh(){
 $('#count').textContent=roster.length;$('#add').disabled=roster.length>=12;
 $('#team-list').innerHTML=roster.map((p,i)=>`<div class="person"><span class="num">${String(i+1).padStart(2,'0')}</span><label>ФИО<input data-i="${i}" data-k="name" value="${esc(p.name)}" placeholder="Фамилия Имя Отчество"></label><label>Должность<input data-i="${i}" data-k="role" value="${esc(p.role)}" placeholder="Должность"></label><button class="remove" data-remove="${i}" aria-label="Удалить">×</button></div>`).join('');
 $all('#team-list input').forEach(el=>el.addEventListener('input',e=>roster[+e.target.dataset.i][e.target.dataset.k]=e.target.value));
 $all('[data-remove]').forEach(el=>el.addEventListener('click',()=>{roster.splice(+el.dataset.remove,1);refresh()}));
}
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
$('#add').onclick=()=>{if(roster.length<12){roster.push({name:'',role:''});refresh()}};
function updateFile(input,label){const f=input.files[0];$(label).textContent=f?`${f.name} · ${size(f.size)}`:'Выберите файл';$('#results').hidden=true;ready()}
function size(n){return n<1048576?`${Math.ceil(n/1024)} КБ`:`${(n/1048576).toFixed(1)} МБ`}
function ready(){const yes=storesFile.files.length&&employeesFile.files.length;$('#build').disabled=!yes;$('#status').textContent=yes?'Обе таблицы выбраны. Настройте команду и сформируйте сводку.':'Выберите обе таблицы, чтобы начать.'}
storesFile.onchange=()=>updateFile(storesFile,'#stores-name');
employeesFile.onchange=async()=>{
 updateFile(employeesFile,'#employees-name');
 const file=employeesFile.files[0];if(!file)return;
 $('#status').textContent='Читаю ФИО из таблицы сотрудников…';$('#status').style.color='var(--muted)';
 try{
  const parsed=await readBook(file);const rows=parsed.rows;const pos=locate(rows,'ФИО');
  if(!pos)throw Error('В таблице сотрудников не найден столбец «ФИО».');
  const seen=new Set(),names=[];
  for(let r=pos.r+1;r<rows.length;r++){
   const name=String(rows[r]?.[pos.c]??'').trim();
   if(!name||name.toLowerCase()==='сеть'||seen.has(name.toLocaleLowerCase('ru')))continue;
   seen.add(name.toLocaleLowerCase('ru'));names.push(name);
  }
  if(!names.length)throw Error('В столбце «ФИО» не нашёл сотрудников.');
  const oldRoles=new Map(roster.map(p=>[p.name.toLocaleLowerCase('ru'),p.role]));
  roster.splice(0,roster.length,...names.slice(0,12).map(name=>({name,role:oldRoles.get(name.toLocaleLowerCase('ru'))||''})));
  refresh();
  $('#status').textContent=names.length>12?`Загружено 12 из ${names.length} ФИО. Должности можно заполнить в списке команды.`:`Загружено ФИО: ${names.length}. Заполните должности в списке команды.`;
  $('#status').style.color='var(--orange2)';
 }catch(e){$('#status').textContent=e.message||String(e);$('#status').style.color='#ff8069'}
};
async function readBook(file){const wb=XLSX.read(await file.arrayBuffer(),{type:'array',raw:true});return{book:wb,rows:XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:null,raw:true})}}
function locate(rows,label){for(let r=0;r<rows.length;r++)for(let c=0;c<(rows[r]||[]).length;c++)if(typeof rows[r][c]==='string'&&rows[r][c].trim()===label)return{r,c};return null}
function mapCols(rows,idLabel){const p=locate(rows,idLabel);if(!p)throw Error(`Не найден столбец «${idLabel}».`);const groupRow=p.r-2,map={id:p.c,head:p.r};const direct={'Выручка общая\nруб':'revenue','Выручка тел\nруб':'phonesRevenue','Тел шт':'phones','Общая доля %':'share','Общий AR ДОП':'ar','Общий Средний чек':'avg','Место в рейтинге':'rank'};for(const [label,key] of Object.entries(direct)){const q=locateInRows(rows,label,[p.r,groupRow]);if(q)map[key]=q.c}const groups={'Оборот руб':'turnover','Оборот шт':'turnoverQty','Доля %':'shareCats','AR':'arCats','Средний чек':'avgCats'};const keys={'Аксессуары':'accessories','Настройки':'settings','Гарантии':'warranty','Наценки':'markup','Страхование ВСК':'vsk','Карты Re:Premium':'cards'};for(const [label,key]of Object.entries(groups)){const gp=locateInRows(rows,label,[groupRow]);if(!gp)continue;const cols={};for(let c=gp.c;c<Math.min(gp.c+7,(rows[p.r]||[]).length);c++){const v=rows[p.r]?.[c];if(keys[v]&&!cols[keys[v]])cols[keys[v]]=c}map[key]=cols}return map}
function locateInRows(rows,label,inds){for(const r of inds)if(r>=0)for(let c=0;c<(rows[r]||[]).length;c++)if(typeof rows[r][c]==='string'&&rows[r][c].trim()===label)return{r,c};return null}
function rowFor(rows,map,name){for(let r=map.head+1;r<rows.length;r++)if(String(rows[r]?.[map.id]??'').trim()===name)return r;return -1}
function record(rows,map,r){const o={};for(const k of ['revenue','phonesRevenue','phones','share','ar','avg','rank'])if(map[k]!=null)o[k]=num(rows[r]?.[map[k]]);for(const g of ['turnover','turnoverQty','shareCats','arCats','avgCats'])if(map[g])o[g]=Object.fromEntries(Object.entries(map[g]).map(([k,c])=>[k,num(rows[r]?.[c]) ]));return o}
function num(v){if(typeof v==='number')return v;if(v==null||v==='')return 0;return Number(String(v).replace(/\s/g,'').replace(',','.'))||0}
function allColumns(rows,map){
 const groupRow=map.head-2,weightRow=map.head-3,limit=Math.max(...rows.map(r=>(r||[]).length));let group='',weight='';const out=[];
 for(let c=0;c<limit;c++){
  const g=String(rows[groupRow]?.[c]??'').trim(),w=String(rows[weightRow]?.[c]??'').trim(),sub=String(rows[map.head]?.[c]??'').trim();
  if(g)group=g;if(w)weight=w;
  if(!sub)continue;
  const parts=[];const groupIsWeight=/^\d+(?:[.,]\d+)?%$/.test(group);if(group&&!groupIsWeight&&!(sub==='Место в рейтинге'&&group==='Общий Средний чек'))parts.push(group);if(sub.startsWith('Баллы за'))parts.splice(0,parts.length);if(sub!==group)parts.push(sub);
  out.push({index:c,label:parts.join(' · ')||`Столбец ${c+1}`});
 }
 const counts={};for(const col of out){const n=counts[col.label]||0;counts[col.label]++;if(n)col.label+=` (${n+1})`}
 return out;
}
function allDataRow(rows,cols,row){return Object.fromEntries(cols.map(c=>[c.label,rows[row]?.[c.index]??null]))}
function allEmployeeRows(rows,map,cols){const out=[];for(let r=map.head+1;r<rows.length;r++){const name=String(rows[r]?.[map.id]??'').trim();if(!name)continue;const data=allDataRow(rows,cols,r);out.push({name,data,rank:num(rows[r]?.[map.rank])})}return out}
function fmt(v,dec=0){return Number(v||0).toLocaleString('ru-RU',{minimumFractionDigits:dec,maximumFractionDigits:dec})}
function csv(rows){return '\ufeff'+rows.map(r=>r.map(v=>'"'+String(v??'').replaceAll('"','""')+'"').join(';')).join('\r\n')}
$('#build').onclick=async()=>{const b=$('#build');b.disabled=true;b.textContent='Считаю…';$('#status').textContent='Читаю листы и сопоставляю данные…';try{const [sw,ew]=await Promise.all([readBook(storesFile.files[0]),readBook(employeesFile.files[0])]);const sm=mapCols(sw.rows,'Подразделение'),em=mapCols(ew.rows,'ФИО');const names=$('#stores-list').value.split(',').map(x=>x.trim()).filter(Boolean);if(!names.length||names.length>2)throw Error('Укажите один или два магазина через запятую.');const shops=names.map(name=>{const r=rowFor(sw.rows,sm,name);if(r<0)throw Error(`Магазин «${name}» не найден в таблице.`);return{name,data:record(sw.rows,sm,r)}});const people=roster.map(p=>{const full=p.name.trim();if(!full)throw Error('Заполните ФИО у всех сотрудников.');const surname=full.split(/\s+/)[0];let r=-1;for(let i=em.head+1;i<ew.rows.length;i++)if(String(ew.rows[i]?.[em.id]??'').trim().split(/\s+/)[0]===surname){r=i;break}if(r<0)throw Error(`Сотрудник «${full}» не найден в таблице.`);return{name:String(ew.rows[r][em.id]),role:p.role,data:record(ew.rows,em,r)}});if(!people.length)throw Error('Добавьте минимум одного сотрудника.');people.sort((a,b)=>a.data.rank-b.data.rank);const storeCols=allColumns(sw.rows,sm),employeeCols=allColumns(ew.rows,em);
  const networkIndex=rowFor(sw.rows,sm,'Сеть');
  if(networkIndex<0)throw Error('В таблице магазинов не найдена строка «Сеть» со статистикой города.');
  const network=allDataRow(sw.rows,storeCols,networkIndex),networkRecord=record(sw.rows,sm,networkIndex);
  const storeDetails=shops.map(s=>({name:s.name,data:allDataRow(sw.rows,storeCols,rowFor(sw.rows,sm,s.name))}));
  const employeeRows=allEmployeeRows(ew.rows,em,employeeCols).sort((a,b)=>a.rank-b.rank);
  resultData={city:$('#city').value.trim(),shops,people,network,networkRecord,storeDetails,employeeRows,storeCols,employeeCols,storeSheet:sw.book.SheetNames[0],employeeSheet:ew.book.SheetNames[0]};render(resultData);$('#status').textContent='Сводка готова. Можно скачать CSV-отчёт.';$('#status').style.color='#7eac8a'}catch(e){$('#status').textContent=e.message||String(e);$('#status').style.color='#ff8069'}finally{b.disabled=false;b.innerHTML='Обновить сводку <span>↗</span>'}};
function formatValue(v){if(v==null||v==='')return'—';if(typeof v==='number')return fmt(v,Number.isInteger(v)?0:2);return esc(v)}
function metricTable(obj){return `<div class="metric-list">${Object.entries(obj).map(([k,v])=>`<div><span>${esc(k)}</span><b>${formatValue(v)}</b></div>`).join('')}</div>`}
async function downloadPresentation(d){
 if(typeof JSZip==='undefined')throw Error('Не загрузилась библиотека PowerPoint. Обновите страницу.');
 const response=await fetch('assets/template.pptx');if(!response.ok)throw Error('Не удалось загрузить шаблон презентации.');
 const zip=await JSZip.loadAsync(await response.arrayBuffer()),parser=new DOMParser(),serializer=new XMLSerializer(),P='http://schemas.openxmlformats.org/presentationml/2006/main',A='http://schemas.openxmlformats.org/drawingml/2006/main';
 const read=async n=>parser.parseFromString(await zip.file(`ppt/slides/slide${n}.xml`).async('string'),'application/xml'),els=(doc,tag)=>[...doc.getElementsByTagNameNS(P,tag)];
 function byName(doc,name){for(const tag of ['sp','pic'])for(const el of els(doc,tag))if(el.getElementsByTagNameNS(P,'cNvPr')[0]?.getAttribute('name')===name)return el;return null}
 function set(doc,name,text){const el=byName(doc,name),ts=el?[...el.getElementsByTagNameNS(A,'t')]:[];if(!ts.length)return false;ts[0].textContent=String(text??'');ts.slice(1).forEach(t=>t.textContent='');return true}
 function save(n,doc){zip.file(`ppt/slides/slide${n}.xml`,serializer.serializeToString(doc))}
 function city(doc){for(const el of els(doc,'sp'))for(const t of [...el.getElementsByTagNameNS(A,'t')])t.textContent=(t.textContent||'').replace(/БАРНАУЛ/g,d.city.toLocaleUpperCase('ru')).replace(/Барнаул/g,d.city)}
 function m(v){return num(v).toLocaleString('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2})}function n(v){return num(v).toLocaleString('ru-RU',{maximumFractionDigits:0})}function topMetric(obj,needle){const k=Object.keys(obj||{}).find(x=>x.toLowerCase().includes(needle.toLowerCase()));return k?obj[k]:0}function short(full){return String(full||'').trim().split(/\s+/).slice(0,2).join(' ')}const storeRows=d.shops;
 function setTasks(doc,slideNum,lines){const tree=doc.getElementsByTagNameNS(P,'spTree')[0],pic=els(doc,'pic').find(x=>x.getElementsByTagNameNS(P,'cNvPr')[0]?.getAttribute('name')==='Рисунок 9');if(pic)tree.removeChild(pic);set(doc,'TextBox 2',slideNum===3?'Задачи на прошедшую неделю':'Задачи на следующую неделю');set(doc,'TextBox 8','Задачи и ответственные');
  const seed=byName(doc,'TextBox 8');if(!seed)return;const box=seed.cloneNode(true),nv=box.getElementsByTagNameNS(P,'cNvPr')[0];nv.setAttribute('id','900');nv.setAttribute('name','Editable tasks');const off=box.getElementsByTagNameNS(A,'off')[0],ext=box.getElementsByTagNameNS(A,'ext')[0];off.setAttribute('x','731520');off.setAttribute('y','1371600');ext.setAttribute('cx','10515600');ext.setAttribute('cy','4114800');const tx=box.getElementsByTagNameNS(P,'txBody')[0],paras=[...tx.getElementsByTagNameNS(A,'p')],prototype=paras[0];paras.forEach(q=>tx.removeChild(q));const values=(lines||'').split(/\n+/).map(x=>x.trim()).filter(Boolean).slice(0,12);if(!values.length)values.push('');for(const line of values){const p=prototype.cloneNode(true),texts=[...p.getElementsByTagNameNS(A,'t')];if(texts.length){texts[0].textContent=line?`•  ${line}`:'';texts.slice(1).forEach(t=>t.textContent='')}tx.appendChild(p)}tree.appendChild(box)
 }
 // Обновляем только текстовые места штатного шаблона: все мастер-слайды, логотипы, иллюстрации и оформление сохранены.
 const s1=await read(1);set(s1,'TextBox 3',$('#cover-theme').value.trim()||'Итоги недели');set(s1,'TextBox 4',$('#cover-date').value.trim());set(s1,'TextBox 5',`${d.city} • командная встреча`);set(s1,'TextBox 7',$('#cover-week').value||'1');city(s1);save(1,s1);
 const s2=await read(2),slots=[[8,9],[13,14],[18,19],[23,24],[28,29],[33,34]];set(s2,'TextBox 2',`Команда ${d.city} 2026`);d.people.slice(0,6).forEach((p,i)=>{set(s2,`TextBox ${slots[i][0]}`,short(p.name));set(s2,`TextBox ${slots[i][1]}`,p.role||'')});for(let i=d.people.length;i<6;i++){set(s2,`TextBox ${slots[i][0]}`,'');set(s2,`TextBox ${slots[i][1]}`,'')}city(s2);save(2,s2);
 const s3=await read(3);setTasks(s3,3,$('#tasks-last').value);city(s3);save(3,s3);
 const s4=await read(4);storeRows.slice(0,2).forEach((shop,i)=>{const b=i?24:0,x=shop.data;set(s4,`TextBox ${18+b}`,shop.name.toLocaleUpperCase('ru'));set(s4,`TextBox ${20+b}`,`${n(x.rank)}-е место`);set(s4,`TextBox ${22+b}`,m(x.revenue));set(s4,`TextBox ${24+b}`,m(x.phonesRevenue));set(s4,`TextBox ${26+b}`,n(x.phones));for(const[id,key]of [[29,'accessories'],[31,'settings'],[33,'warranty'],[35,'markup'],[37,'vsk'],[39,'cards']])set(s4,`TextBox ${id+b}`,m(x.turnover?.[key]))});city(s4);save(4,s4);
 const s5=await read(5),ns=d.networkRecord?.share||0,na=d.networkRecord?.ar||0;storeRows.slice(0,2).forEach((shop,i)=>{const sh=i?14:9,ar=i?24:19;set(s5,`TextBox ${sh}`,`${shop.name} • общая доля`);set(s5,`TextBox ${sh+1}`,`${num(shop.data.share).toLocaleString('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2})} %`);set(s5,`TextBox ${sh+2}`,`Средний по сети: ${num(ns).toLocaleString('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2})} %`);set(s5,`TextBox ${ar}`,`${shop.name} • общий AR доп`);set(s5,`TextBox ${ar+1}`,num(shop.data.ar).toLocaleString('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2}));set(s5,`TextBox ${ar+2}`,`Средний по сети: ${num(na).toLocaleString('ru-RU',{minimumFractionDigits:2,maximumFractionDigits:2})}`)});city(s5);save(5,s5);
 const ranked=[...d.people].sort((a,b)=>a.data.rank-b.data.rank).slice(0,6),s6=await read(6);ranked.forEach((p,i)=>{const b=14+12*i,x=p.data;set(s6,`TextBox ${b+2}`,p.name);set(s6,`TextBox ${b+4}`,`№${n(x.rank)}`);set(s6,`TextBox ${b+6}`,m(x.revenue));set(s6,`TextBox ${b+8}`,m(x.phonesRevenue));set(s6,`TextBox ${b+10}`,n(x.phones));set(s6,`TextBox ${b+11}`,`Акс ${m(x.turnover?.accessories)} • Настр ${m(x.turnover?.settings)} • Гарантии ${m(x.turnover?.warranty)} • Наценки ${m(x.turnover?.markup)} • ВСК ${m(x.turnover?.vsk)} • Карты ${m(x.turnover?.cards)}`)});city(s6);save(6,s6);
 const s7=await read(7);ranked.forEach((p,i)=>{const b=15+11*i,x=p.data;set(s7,`TextBox ${b+2}`,String(p.name).trim().split(/\s+/).slice(0,2).map((w,j)=>j?`${w[0]}.`:w).join(' '));set(s7,`TextBox ${b+4}`,num(x.ar).toFixed(2));set(s7,`TextBox ${b+6}`,m(x.avg));const a=x.arCats||{},c=x.avgCats||{};set(s7,`TextBox ${b+8}`,`Акс ${num(a.accessories).toFixed(2)} • Настр ${num(a.settings).toFixed(2)} • Гарант ${num(a.warranty).toFixed(2)} • ВСК ${num(a.vsk).toFixed(2)} • Карты ${num(a.cards).toFixed(2)}`);set(s7,`TextBox ${b+10}`,`Акс ${m(c.accessories)} • Настр ${m(c.settings)} • Гарант ${m(c.warranty)} • Нацен ${m(c.markup)} • ВСК ${m(c.vsk)} • Карты ${m(c.cards)}`)});city(s7);save(7,s7);
 const s8=await read(8),best=ranked.slice(0,3),bs=[[23,24],[33,34],[18,19]];best.forEach((p,i)=>{set(s8,`TextBox ${bs[i][0]}`,short(p.name));set(s8,`TextBox ${bs[i][1]}`,p.role||'')});city(s8);save(8,s8);
 const s9=await read(9),notes=($('#important-notes').value||'').split(/\n+/).map(x=>x.trim()).filter(Boolean).slice(0,3);set(s9,'TextBox 1','Важные моменты');notes.forEach((v,i)=>{set(s9,`TextBox ${6+i*4}`,v.split(' — ')[0]);set(s9,`TextBox ${7+i*4}`,v.includes(' — ')?v.slice(v.indexOf(' — ')+3):'')});city(s9);save(9,s9);
 const s10=await read(10);setTasks(s10,10,$('#tasks-next').value);city(s10);save(10,s10);
 const s11=await read(11);city(s11);save(11,s11);
 // Replace only employee portraits with neutral avatar illustrations; keep the template logo media untouched.
 const relNs='http://schemas.openxmlformats.org/package/2006/relationships',rNs='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 async function avatarBlob(index){const palettes=[['E11F2A','F7C7CB'],['149CCB','C5EAF5'],['F9A13B','FBE5C6'],['536A86','D8E0EA'],['68727E','DCE1E6'],['3A8F7A','CDE9E1']];const [c,bg]=palettes[index%palettes.length];const svg=`<svg xmlns="http://www.w3.org/2000/svg" width="512" height="512" viewBox="0 0 512 512"><rect width="512" height="512" rx="48" fill="#${bg}"/><circle cx="256" cy="204" r="94" fill="#${c}"/><path d="M72 512c12-116 76-182 184-182s172 66 184 182" fill="#${c}"/><circle cx="226" cy="194" r="9" fill="#fff" opacity=".55"/></svg>`;const img=new Image();img.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(svg);await new Promise((ok,bad)=>{img.onload=ok;img.onerror=bad});const canvas=document.createElement('canvas');canvas.width=512;canvas.height=512;canvas.getContext('2d').drawImage(img,0,0);return await new Promise(resolve=>canvas.toBlob(resolve,'image/jpeg',.92))}
 function relationId(doc,pictureName){const pic=byName(doc,pictureName),blip=pic?.getElementsByTagNameNS(A,'blip')[0];return blip?.getAttributeNS(rNs,'embed')}
 async function replaceRelTarget(slideNo,rid,target){const path=`ppt/slides/_rels/slide${slideNo}.xml.rels`,doc=parser.parseFromString(await zip.file(path).async('string'),'application/xml');for(const rel of [...doc.getElementsByTagNameNS(relNs,'Relationship')])if(rel.getAttribute('Id')===rid)rel.setAttribute('Target',target);zip.file(path,serializer.serializeToString(doc))}
 const imgSlots=['Рисунок 38','Рисунок 39','Рисунок 40','Рисунок 41','Рисунок 42','Рисунок 43'],mediaBySlot=[];
 for(let i=0;i<6;i++){const rid=relationId(s2,imgSlots[i]);const path=`ppt/slides/_rels/slide2.xml.rels`,doc=parser.parseFromString(await zip.file(path).async('string'),'application/xml');const rel=[...doc.getElementsByTagNameNS(relNs,'Relationship')].find(x=>x.getAttribute('Id')===rid);if(!rel)continue;const target=rel.getAttribute('Target'),media='ppt/media/'+target.split('/').pop();mediaBySlot[i]=target;zip.file(media,await avatarBlob(i))}
 const podiumPics=['Рисунок 41','Рисунок 43','Рисунок 40'];for(let i=0;i<3;i++){const winner=ranked[i];if(!winner)continue;const sourceIndex=d.people.findIndex(x=>x.name===winner.name);const target=mediaBySlot[Math.max(0,sourceIndex)];if(!target)continue;await replaceRelTarget(8,relationId(s8,podiumPics[i]),target)}
 const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}}),a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=`Planerka_${d.city.replace(/[^\p{L}\p{N}-]+/gu,'_')}.pptx`;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),2000)
}
function render(d){const R=$('#results');R.hidden=false;R.innerHTML=`
 <div class="result-head"><div><div class="eyebrow">ПОЛНЫЙ РАЗБОР · ${esc(d.city||'ГОРОД')}</div><h2>Статистика города</h2></div><div class="export-actions"><button id="download" class="export">Скачать CSV ↓</button><button id="download-pptx" class="export export-primary">Презентация для конференции ↗</button></div></div>
 <article class="detail-card"><div class="detail-title"><span class="step">01</span><h3>Город / сеть</h3><span class="muted">Все показатели из «${esc(d.storeSheet)}»</span></div>${metricTable(d.network)}</article>
 <div class="detail-title section-title"><span class="step">02</span><h3>Магазины</h3></div>
 <div class="store-details">${d.storeDetails.map((s,i)=>`<article class="detail-card"><div class="detail-title"><span class="step">МАГАЗИН ${i+1}</span><h3>${esc(s.name)}</h3></div>${metricTable(s.data)}</article>`).join('')}</div>
 <div class="detail-title section-title"><span class="step">03</span><h3>Рейтинг сотрудников</h3><span class="muted">Все ${d.employeeRows.length} строк из «${esc(d.employeeSheet)}», по возрастанию места</span></div>
 <div class="table-wrap"><table class="wide-table"><thead><tr>${d.employeeCols.map(c=>`<th>${esc(c.label)}</th>`).join('')}</tr></thead><tbody>${d.employeeRows.map(p=>`<tr>${d.employeeCols.map(c=>`<td>${formatValue(p.data[c.label])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>
 <div class="detail-title section-title"><span class="step">04</span><h3>Каждый сотрудник</h3><span class="muted">Подробная карточка со всеми его показателями</span></div>
 <div class="employee-details">${d.employeeRows.map((p,i)=>`<details class="detail-card employee-card" ${i<1?'open':''}><summary><span class="step">${String(i+1).padStart(2,'0')}</span><b>${esc(p.name)}</b><span class="summary-rank">${p.rank?`Место ${fmt(p.rank)}`:''}</span></summary>${metricTable(p.data)}</details>`).join('')}</div>`;
 $('#download-pptx').onclick=async()=>{const btn=$('#download-pptx');btn.disabled=true;btn.textContent='Готовлю презентацию…';$('#status').textContent='Создаю читаемую конференционную презентацию…';try{await downloadPresentation(d);$('#status').textContent='Готовая презентация скачана.';$('#status').style.color='#149CCB'}catch(e){$('#status').textContent=e.message||String(e);$('#status').style.color='#E11F2A'}finally{btn.disabled=false;btn.textContent='Презентация для конференции ↗'}};
 $('#download').onclick=()=>{
  const rows=[['ТИП','ОБЪЕКТ','ПОКАЗАТЕЛЬ','ЗНАЧЕНИЕ']];
  for(const [k,v]of Object.entries(d.network))rows.push(['Город / сеть',d.city,k,v]);
  for(const s of d.storeDetails)for(const[k,v]of Object.entries(s.data))rows.push(['Магазин',s.name,k,v]);
  for(const p of d.employeeRows)for(const[k,v]of Object.entries(p.data))rows.push(['Сотрудник',p.name,k,v]);
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv(rows)],{type:'text/csv;charset=utf-8'}));a.download='polnaya_statistika.csv';a.click();URL.revokeObjectURL(a.href)
 }
}
refresh();
