'use strict';
const buildNumber=new URL(document.currentScript.src).searchParams.get('v');
document.getElementById('buildNumber').textContent='Сборка №'+buildNumber;
const $=id=>document.getElementById(id), esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])), norm=v=>String(v??'').trim().toLowerCase().replace(/ё/g,'е').replace(/\s+/g,' ');
const blank={version:1,catalog:[],aliases:{},settings:{},format:{}};
let db=JSON.parse(localStorage.getItem('true-post-v1')||JSON.stringify(blank)),boxes=[];
function save(next){localStorage.setItem('true-post-v1',JSON.stringify(next));db=next;stats()}
let catalogIndex;
function stats(){catalogIndex=createCatalogIndex(db.catalog);catalogIndex.aliases=new Map([...Object.entries(warehouseProducts),...Object.entries(db.aliases)].map(([key,product])=>[productAliasKey(key),product]));catalogIndex.names=new Set([...catalogIndex.aliases.keys(),...db.catalog.map(x=>productAliasKey(x.product))]);showDirectory();$('products').innerHTML=[...new Set(db.catalog.map(x=>x.product))].map(v=>'<option value="'+esc(v)+'">').join('')}
function msg(v){
  $('status').textContent='';
  $('wbStatus').textContent='';
  const target=$('wbStatus').closest('[data-tab]').hidden?'status':'wbStatus';
  $(target).textContent=v;
}
function on(id,fn,event='click'){$(id).addEventListener(event,async e=>{e.preventDefault();msg('');try{await fn(e)}catch(err){msg(err.message)}})}
function fail(v){throw Error(v)}
function download(name,data,type){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)}
function tab(name){document.querySelectorAll('section').forEach(s=>s.hidden=s.dataset.tab!==name);document.querySelectorAll('nav button').forEach(b=>{b.classList.toggle('active',b.textContent===name);b.setAttribute('aria-current',b.textContent===name?'page':'false')});msg('')}
for(const s of document.querySelectorAll('section')){const b=document.createElement('button');b.textContent=s.dataset.tab;b.onclick=()=>tab(b.textContent);document.querySelector('nav').append(b)}tab('Сборочное задание');stats();
async function workbook(data){const w=new ExcelJS.Workbook();await w.xlsx.load(data);return w}
function grid(s){const rows=[];s.eachRow(r=>rows.push(r.values.slice(1).map((_,i)=>r.getCell(i+1).master.address===r.getCell(i+1).address?r.getCell(i+1).text.trim():'')));return rows}
async function fileBook(input){const f=input.files[0];if(!f)fail('Выберите файл XLSX.');return workbook(await f.arrayBuffer())}
async function writeBook(name,rows,assembly=false){
  const w=new ExcelJS.Workbook(),s=w.addWorksheet('Sheet1');
  let previousBox;
  for(const values of rows){
    const row=s.addRow(assembly?values.slice(0,6):values);
    if(!assembly)continue;
    if(values.length===1){
      s.mergeCells(row.number,1,row.number,4);
      row.font={bold:true};
      row.getCell(1).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFD5E4D7'}};
      previousBox=undefined;
    }else if(row.number>1&&values[6]){
      // A note moves with the barcode cell when a row is inserted or moved.
      row.getCell(1).note='WB-box:'+values[6];
      if(previousBox&&previousBox!==values[6]){
        for(let i=1;i<=6;i++)row.getCell(i).border={top:{style:'thin',color:{argb:'FFB9C5B9'}}};
      }
      previousBox=values[6];
    }
  }
  const header=s.getRow(1);
  header.font={bold:true};
  if(assembly){
    header.alignment={wrapText:true,vertical:'middle'};
    header.height=29;
  }
  s.columns.forEach((c,i)=>c.width=(assembly?[17,13,18,17,8,22]:[24,20,24])[i]||22);
  s.views=[{state:'frozen',ySplit:1}];
  download(name,await w.xlsx.writeBuffer(),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

on('catalog',async()=>{const w=await fileBook($('catalog'));function choose(i){const rows=grid(w.worksheets[i]);if(!rows.length)fail('Пустой лист');let head=rows.findIndex(r=>r.some(v=>/баркод|штрихкод|barcode/i.test(v)));if(head<0)head=0;const h=rows[head],keys=['barcode','product','color','size'],labels=['Баркод','Изделие / артикул','Цвет','Размер'],patterns=[/баркод|штрихкод|barcode/i,/изделие|артикул продавца|номенклатура|наименование/i,/цвет/i,/размер/i];$('mapping').innerHTML='<label>Лист<select id="sheetpick">'+w.worksheets.map((s,j)=>'<option '+(j===i?'selected':'')+'>'+esc(s.name)+'</option>').join('')+'</select></label>'+keys.map((k,j)=>'<label>'+labels[j]+'<select id="m'+k+'">'+(k==='color'?'<option value="-1" '+(!h.some(x=>/цвет/i.test(x))?'selected':'')+'>Цвет из артикула</option>':'')+h.map((v,n)=>'<option value="'+n+'" '+(n===h.findIndex(x=>patterns[j].test(x))?'selected':'')+'>'+esc(v)+'</option>').join('')+'</select></label>').join('')+'<button id="applycat">Сохранить перечень</button>';$('sheetpick').onchange=e=>choose(e.target.selectedIndex);on('applycat',()=>{const indices=keys.map(k=>+$('m'+k).value);if(new Set(indices).size!==4)fail('Выберите разные столбцы или режим «Цвет из артикула»');const catalog=rows.slice(head+1).filter(r=>r.some(Boolean)).map((r,i)=>{const item=Object.fromEntries(keys.map((k,j)=>[k,String(r[indices[j]]||'').trim()]));if(indices[2]===-1){const m=item.product.match(/^(.+)_([^_]+?)(_[пp])?$/i);if(!m)fail('Не удалось выделить цвет из артикула '+item.product);item.article=item.product;item.product=m[1].trim();item.color=m[2].trim();if(/^\*?\s*[пp]$/i.test(item.color)){const split=item.product.lastIndexOf('_');if(split>0){item.color=item.product.slice(split+1)+'_'+item.color;item.product=item.product.slice(0,split)}}}if(!Object.values(item).every(Boolean))fail('Неполная позиция в строке '+(head+i+2));return item});if(!catalog.length)fail('Перечень пуст');save({...db,catalog,format:{columns:indices}});$('mapping').replaceChildren();msg('Перечень сохранён')})}choose(0)},'change');
on('alias',e=>{const f=e.target.elements;save({...db,aliases:{...db.aliases,[norm(f.abbr.value)]:f.product.value.trim()}});e.target.reset()},'submit');
on('backup',()=>download('true-post.json',JSON.stringify(db,null,2),'application/json'));
on('restore',async()=>{const d=JSON.parse(await $('restore').files[0].text());if(d.version!==1||!Array.isArray(d.catalog)||!d.catalog.every(v=>v&&['barcode','product','color','size'].every(k=>typeof v[k]==='string'&&v[k]))||![d.aliases,d.settings,d.format].every(o=>o&&typeof o==='object'&&!Array.isArray(o))||!Object.values(d.aliases).every(v=>typeof v==='string'))fail('Несовместимая база');if(confirm('Заменить текущую базу данными из файла?'))save(d)},'change');
const draftKey='true-post-assembly-draft-v1';
function palletCaption(pallet){
  return /^\d+$/.test(pallet)?'№'+pallet:pallet;
}
function groupBoxesByPallet(source){
  const pallets=new Map();
  source.forEach((box,index)=>{
    const pallet=String(box.p).trim().replace(/^№\s*\?$/, '?');
    if(!pallets.has(pallet))pallets.set(pallet,[]);
    pallets.get(pallet).push({box,index});
  });
  return [...pallets.values()].flat();
}
function saveDraft(){
  if(!boxes.length)return;
  try{
    localStorage.setItem(draftKey,JSON.stringify({order:'pallet',boxes,codes:assemblyBoxCodes?[...assemblyBoxCodes]:null}));
    $('draftStatus').textContent='Черновик сохранён в этом браузере.';
  }catch{
    $('draftStatus').textContent='Не удалось сохранить черновик. Изменения пока доступны на этой странице.';
  }
}
function restoreDraft(){
  try{
    const draft=JSON.parse(localStorage.getItem(draftKey)||'null');
    if(!draft?.boxes?.length)return;
    const codes=draft.codes?new Map(draft.codes):null;
    const legacy=draft.order!=='pallet';
    const ordered=groupBoxesByPallet(draft.boxes);
    boxes=ordered.map(({box})=>box);
    assemblyBoxCodes=codes && new Map(ordered.flatMap(({index},i)=>{
      const code=codes.get(String(index+1));
      return code?[[String(i+1),code]]:[];
    }));
    $('assemblyBoxCodesPanel').hidden=false;
    $('draftTools').hidden=false;
    review();
    $('draftStatus').textContent='Черновик восстановлен.';
    if(codes)$('assemblyBoxCodesStatus').textContent=legacy
      ? 'Восстановлены ШК из старого черновика. Чтобы назначить их в новом порядке, загрузите полный список ШК заново.'
      : 'Восстановлено ШК коробов: '+codes.size+' из '+boxes.length+'.';
  }catch{
    $('draftTools').hidden=false;
    $('saveDraft').disabled=true;
    $('draftStatus').textContent='Не удалось открыть сохранённый черновик.';
  }
}
$('saveDraft').onclick=saveDraft;
on('parse', async()=>{
  const button=$('parse'), status=$('parseStatus'), result=[];
  const sources=layoutSources().map(source=>({...source,fill:sourceFill(source)}));
  const urls=sources.filter(source=>source.url), files=sources.filter(source=>source.file);
  const counts=[];
  async function collect(buffer,source){
    const records=await readLayout(buffer,source.label,source.fill);
    result.push(...records);
    const color=fillOptions.find(([value])=>value===source.fill)?.[1]||'#'+source.fill;
    counts.push(source.label+' · '+color+' · коробок: '+records.length);
  }
  button.disabled=true;
  const show=t=>status.textContent=t;
  try {
    if(!urls.length&&!files.length)fail('Вставьте ссылку или выберите XLSX.');
    $('layoutLoading').hidden=false;
    for(const [i,source] of urls.entries()){
      const url=new URL(source.url), id=url.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/)?.[1];
      if(url.hostname!=='docs.google.com'||!id)fail('Нужна ссылка на Google Таблицу.');
      const gid=new URLSearchParams(url.hash.slice(1)).get('gid')||url.searchParams.get('gid');
      const link='https://docs.google.com/spreadsheets/d/'+id+'/export?format=xlsx'+(gid?'&gid='+encodeURIComponent(gid):'');
      show('Загружаю склад '+(i+1)+' из '+urls.length+'…');
      let buffer;
      try{
        const response=await fetch(link,{signal:AbortSignal.timeout(240000)});
        if(!response.ok)throw Error();
        const reader=response.body.getReader(),chunks=[];let bytes=0;
        for(;;){const {done,value}=await reader.read();if(done)break;chunks.push(value);bytes+=value.length;show('Склад '+(i+1)+' · загружено '+(bytes/1048576).toFixed(1)+' МБ…')}
        buffer=await new Blob(chunks).arrayBuffer();
        if(new Uint8Array(buffer)[0]!==80)throw Error();
      }catch{show('Браузер не смог скачать склад. Откройте XLSX по ссылке, выберите скачанный файл и уберите ссылку из поля. ');const a=document.createElement('a');a.href=link;a.textContent='Скачать расстановку';status.append(a);return}
      show('Ищу коробки выбранного цвета · '+source.label+'…');
      await collect(buffer,source);
    }
    for(const source of files){show('Читаю '+source.label+'…');await collect(await source.file.arrayBuffer(),source)}
    if(!result.length)fail('На выбранных листах нет коробок с указанной заливкой.\n'+counts.join('\n'));
    const nextBoxes=result.map(b=>{
      const items=decode(b.raw), incomplete=items.some(x=>!x.size||!x.qty);
      return {...b,items,incomplete,manual:Boolean(b.comment)||incomplete};
    });
    if(boxes.length && !confirm('Заменить текущий черновик новой сборкой?')){show('Текущий черновик сохранён.');return}
    showReady=false;
    resetAssemblyBoxCodes();
    boxes=groupBoxesByPallet(nextBoxes).map(({box})=>box);
    $('assemblyBoxCodesPanel').hidden=false;
    $('draftTools').hidden=false;
    $('saveDraft').disabled=false;
    review();
    saveDraft();
    show('Найдено коробок: '+boxes.length+'\n'+counts.join('\n'));
  }catch(err){show(err.message)}finally{button.disabled=false;$('layoutLoading').hidden=true}
});
function review(){reviewContents();
on('assembly',()=>writeBook(assemblyBoxCodes?'Сборочный со ШК.xlsx':'Сборочный.xlsx',assemblyRows(),true));on('direct',()=>templateFile(flat()));on('share',async()=>{const rows=assemblyRows();const bytes=new Uint8Array(await new Response(new Blob([JSON.stringify(rows)]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer());const hash=btoa(Array.from(bytes,b=>String.fromCharCode(b)).join(''));const u=location.href.split('#')[0]+'#assembly='+hash;$('linkout').innerHTML='<label>Ссылка с копией задания для сборки<input readonly value="'+esc(u)+'"></label>';$('linkout').querySelector('input').select();try{await navigator.clipboard.writeText(u);msg('Ссылка скопирована')}catch{msg('Скопируйте выделенную ссылку')}})}
function flat(){const index=boxes.findIndex(b=>b.manual);if(index>=0)fail("Подтвердите содержимое коробки "+(index+1));return boxes.flatMap((b,i)=>b.items.map(x=>{const c=catalogIndex.barcodes.get(x.barcode);if(!c||!Number.isSafeInteger(x.qty)||x.qty<1)fail('Проверьте баркод и количество в коробке '+(i+1));return {...c,qty:x.qty,p:b.p,no:i+1,shk:''}}))}
const assemblyHeader=['Баркод товара','Кол-во товаров','ШК короба','Цвет','Размер','Изделие'];
function assemblyRows(){
  const sections=new Map();
  for(const item of flat()){
    const pallet=String(item.p).trim().replace(/^№\s*\?$/, '?');
    if(!sections.has(pallet))sections.set(pallet,[]);
    const code=assemblyBoxCodes?.get(String(item.no))||'';
    sections.get(pallet).push([item.barcode,item.qty,code,item.color,item.size,item.product,item.no]);
  }
  return [assemblyHeader,...Array.from(sections).flatMap(([pallet,rows])=>[[pallet],...rows])];
}
function readAssembly(rows){let p='';const out=[];for(const r of rows.slice(1)){if(!r.some(Boolean))continue;if(!r[1]&&r[0]){p=r[0];continue}const [barcode,qty,shk,color,size,product,no]=r;if(!barcode||!Number.isSafeInteger(+qty)||+qty<1)fail('Некорректная строка для баркода '+barcode);out.push({barcode:String(barcode),qty:+qty,shk:String(shk||'').trim(),p:String(p),color,size,product:product||catalogIndex.barcodes.get(String(barcode))?.product||'',no})}if(!out.length)fail('Нет товарных строк');return out}
let shared=null;
async function imported(useDraft=false){if(!$('assembled').files.length&&!shared&&(assemblyBoxCodes||(useDraft&&boxes.length)))return readAssembly(assemblyRows());return readImportedSource()}
async function readImportedSource(){if(shared&&!$('assembled').files.length)return readAssembly(shared);const w=await fileBook($('assembled'));const sheet=w.worksheets[0],rows=grid(sheet);let i=0;sheet.eachRow(row=>{const values=rows[i++],note=row.getCell(1).note;const box=typeof note==='string'?note.match(/^WB-box:(\d+)$/)?.[1]:undefined;if(box&&!values[6])values[6]=box});if(!/баркод/i.test(rows[0]?.[0]))fail('Первая колонка должна содержать баркод');return readAssembly(rows)}
function checked(rows){const byBox=new Map(),byCode=new Map();for(const x of rows){const key=x.no?JSON.stringify([x.p,String(x.no)]):null;if(key&&x.shk){if(byBox.has(key)&&byBox.get(key)!==x.shk)fail('В коробке '+x.no+' разные ШК');byBox.set(key,x.shk)}}for(const x of rows){const key=x.no?JSON.stringify([x.p,String(x.no)]):null;x.shk=x.shk||(key&&byBox.get(key));if(!x.shk)fail('Заполните ШК короба для '+x.barcode);const owner=key||x.p;if(byCode.has(x.shk)&&byCode.get(x.shk)!==owner)fail('ШК '+x.shk+' назначен разным коробкам');byCode.set(x.shk,owner)}return rows}
async function templateFile(items){const m=new Map();for(const x of items)m.set(x.barcode,(m.get(x.barcode)||0)+x.qty);await writeBook('template.xlsx',[['Баркод','Количество'],...m])}
const isFbs=()=>$('wbMode').querySelector(':checked').value==='fbs';
const fboHint=$('wb-hint').textContent;
$('wbMode').onchange=()=>{
  const fbs=isFbs();
  $('boxCodesExport').hidden=fbs;
  $('wbHelp').hidden=fbs;
  $('wb-hint').textContent=fbs?'Добавьте сборочный XLSX или используйте текущую проверенную сборку. Для FBS ШК коробов на этом этапе не нужны.':fboHint;
  $('cardsRequirement').textContent=fbs?'Нужны номера палет и коробок из сборочного задания':'Нужны номера палет и ШК коробов';
  msg('');
};
$('wbMode').onchange();
on('template',async()=>templateFile(await imported(isFbs())));
on('final',async()=>writeBook('shk-excel.xlsx',[['Баркод товара','Кол-во товаров','ШК короба'],...checked(await imported()).map(x=>[x.barcode,x.qty,x.shk])]));
on('cards',async()=>{
  const fbs=isFbs();
  const source=await imported(fbs);
  const rows=fbs?source:checked(source);
  const pallets=new Map();
  for(const item of rows){
    if(!item.p)fail('В файле нет номеров палет');
    const boxKey=fbs&&item.no?'number:'+item.no:item.shk;
    if(!boxKey)fail('В файле нет номеров коробок. Скачайте сборочный XLSX во вкладке «Сборочное задание» и загрузите его сюда.');
    if(!pallets.has(item.p))pallets.set(item.p,new Map());
    const groups=pallets.get(item.p);
    if(!groups.has(boxKey))groups.set(boxKey,[]);
    const label=fbs&&item.no?'Коробка №'+item.no:item.shk;
    groups.get(boxKey).push({...item,label});
  }
  const sum=a=>a.reduce((n,x)=>n+x.qty,0);const html=[...pallets].map(([p,groups])=>'<details open><summary>Палета '+esc(palletCaption(p))+' <small>Коробов: '+groups.size+' · Товаров: '+sum([...groups.values()].flat())+' шт.</small></summary>'+[...groups].map(([,a])=>'<article><input type="checkbox"><div><b>'+esc(a[0].label)+'</b> · '+(new Set(a.map(x=>x.barcode)).size===1?'МОНО':'МИКС')+'<br>Итого: '+sum(a)+' шт.</div><ul>'+a.map(x=>'<li>'+esc([x.product||x.barcode,x.color,'размер '+x.size].join(', '))+' — '+x.qty+' шт.</li>').join('')+'</ul></article>').join('')+'</details>').join('');download(fbs?'Задание FBS по палетам.html':'Задание по палетам.html','<!doctype html><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1"><title>Задание по палетам</title><style>body{font:16px Arial;background:#f5f7fa;margin:3vw}details{background:white;border-left:5px solid #2673c5;border-radius:8px;margin:16px 0;overflow:hidden}summary{padding:18px;background:#dceaff;font-weight:bold;cursor:pointer}small{float:right;color:#205b49}article{display:flex;gap:20px;align-items:center;padding:14px;border-top:1px solid #ddd}article:has(:checked){opacity:.5}ul{margin:0}</style><h1>Задание по палетам</h1>'+html,'text/html;charset=utf-8')
});
on('packing',e=>{
  const fields=e.target.elements;
  const count=Number(fields.count.value);
  const warehouse=fields.warehouse.value.trim();
  const supply=fields.supply.value.trim();
  const date=fields.deliveryDate.value;
  if(!warehouse||!supply||!date||!Number.isInteger(count)||count<1||count>999)fail('Проверьте поля');
  const deliveryDate=date.split('-').reverse().join('-');
  const win=window.open('','_blank');
  if(!win)fail('Разрешите открытие окна печати');
  const pages=Array.from({length:count},(_,i)=>{
    const rows=[
      ['Номер палеты',i+1],['Кол-во паллет в поставке',count],
      ['Номер поставки',supply],['Кол-во коробов на данной паллете',16],
      ['Склад назначения',warehouse],['Тип поставки','Короб'],
      ['Наименование поставщика, ИНН','ИП Гладкая А. В.'],['Дата поставки',deliveryDate],
    ];
    return '<article><h1>Упаковочный лист</h1><table>'+
      rows.map(([label,value])=>'<tr><td>'+label+'</td><td>'+esc(value)+'</td></tr>').join('')+
      '</table></article>';
  }).join('');
  win.document.write(`<!doctype html><html lang="ru"><meta charset="utf-8"><title>Упаковочные листы</title>
    <style>
      /* Internal padding reserves print space without browser headers and footers. */
      @page { size: A4; margin: 0; }
      * { box-sizing: border-box; }
      html, body { margin: 0; padding: 0; }
      body { font: 18pt Arial, sans-serif; }
      article { padding: 12mm; }
      article + article { break-before: page; }
      h1 { font-size: 22pt; margin: 0 0 3mm; }
      table { width: 100%; table-layout: fixed; border: 1px solid; border-spacing: 0; }
      td { padding: 3.5mm 4mm; overflow-wrap: anywhere; }
      tr + tr td { border-top: 1px solid; }
      td + td { border-left: 1px solid; font-weight: bold; }
      tr { break-inside: avoid; }
    </style>`+pages+'</html>');
  win.document.close();
  win.focus();
  win.print();
  save({...db,settings:{warehouse}});
},'submit');$('packing').elements.warehouse.value=db.settings.warehouse||'';
if(location.hash.startsWith('#assembly='))(async()=>{const bytes=Uint8Array.from(atob(location.hash.slice(10)),c=>c.charCodeAt(0));const rows=JSON.parse(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'))).text());readAssembly(rows);shared=rows;tab('Файлы для WB');const el=document.createElement('div');el.innerHTML='<h2>Сборочная таблица</h2><button id="getshared">Скачать сборочный XLSX</button><table>'+rows.map(r=>'<tr>'+r.slice(0,6).map(v=>'<td>'+esc(v)+'</td>').join('')+'</tr>').join('')+'</table>';$('sharedSource').append(el);on('getshared',()=>writeBook('Сборочный.xlsx',rows,true))})().catch(()=>msg('Некорректная ссылка на сборку'));

