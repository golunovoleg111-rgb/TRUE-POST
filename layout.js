const parseXml = text => new DOMParser().parseFromString(text,'application/xml');
async function readLayout(buffer, label, selectedColor='FFFF00') {
  const zip=await JSZip.loadAsync(buffer);
  async function xml(path){const f=zip.file(path); if(!f)throw Error('В XLSX отсутствует '+path);return parseXml(await f.async('string'))}
  const book=await xml('xl/workbook.xml'), rels=await xml('xl/_rels/workbook.xml.rels');
  const sheets=Array.from(book.getElementsByTagNameNS('*','sheet'));
  let sheet=sheets.find(s=>/^расстановка(?:\s+1)?$/i.test(s.getAttribute('name')))||sheets[0];
  if(sheets.length>1){const n=prompt('Лист расстановки для '+label+'\n'+sheets.map(s=>s.getAttribute('name')).join('\n'),sheet.getAttribute('name'));sheet=sheets.find(s=>s.getAttribute('name')===n);if(!sheet)throw Error('Лист не выбран')}
  const target=Array.from(rels.documentElement.children).find(r=>r.getAttribute('Id')===sheet.getAttribute('r:id')).getAttribute('Target');
  const path=new URL(target,'https://xlsx.local/xl/workbook.xml').pathname.slice(1);
  const styles=await xml('xl/styles.xml');
  const children=name=>Array.from(styles.getElementsByTagNameNS('*',name)[0].children);
  const basicPalette=['000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF'];
  const palette=Array.from(styles.getElementsByTagNameNS('*','rgbColor'),color=>color.getAttribute('rgb')?.slice(-6).toUpperCase());
  const themeNames=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
  const theme=zip.file('xl/theme/theme1.xml')?await xml('xl/theme/theme1.xml'):null;
  const scheme=theme?.getElementsByTagNameNS('*','clrScheme')[0];
  const themePalette=themeNames.map(name=>{
    const color=scheme?.getElementsByTagNameNS('*',name)[0]?.firstElementChild;
    return (color?.getAttribute('lastClr')||color?.getAttribute('val'))?.toUpperCase();
  });
  const fills=children('fills').map(fill=>{
    const pattern=fill.getElementsByTagNameNS('*','patternFill')[0];
    if(pattern?.getAttribute('patternType')!=='solid')return false;
    const color=pattern.getElementsByTagNameNS('*','fgColor')[0];
    if(!color||Number(color.getAttribute('tint')))return false;
    const rgb=color.getAttribute('rgb')?.slice(-6).toUpperCase();
    const index=color.getAttribute('indexed');
    const themeIndex=color.getAttribute('theme');
    const resolved=rgb||(index!==null?(palette[index]||(+index<16?basicPalette[index%8]:undefined)):themePalette[themeIndex]);
    return resolved===selectedColor;
  });
  const matchingFill=children('cellXfs').map(f=>fills[Number(f.getAttribute('fillId'))]);
  const strings=zip.file('xl/sharedStrings.xml')?Array.from((await xml('xl/sharedStrings.xml')).getElementsByTagNameNS('*','si'),s=>Array.from(s.getElementsByTagNameNS('*','t'),t=>t.textContent).join('')):[];
  const raw=await zip.file(path).async('string'), headers=new Map(), boxes=[];
  const attr=(s,k)=>s.match(new RegExp('\\s'+k+'="([^"]*)"'))?.[1];
  const column=letters=>[...letters].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0);
  // A four-column merge spans both sides of a pallet. Its value may be numeric.
  const palletMerges=new Map();
  for(const merge of raw.matchAll(/<(?:\w+:)?mergeCell\b([^>]*)>/g)){
    const range=attr(merge[1],'ref')?.match(/^([A-Z]+)(\d+):([A-Z]+)\2$/);
    if(range && column(range[3])-column(range[1])===3)palletMerges.set(range[1]+range[2],column(range[3]));
  }
  const cells=[], mergedColumns=new Set();
  for(const m of raw.matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)){
    if(!m[2])continue;
    const a=attr(m[1],'r'), type=attr(m[1],'t'), v=m[2].match(/<(?:\w+:)?v>([^<]*)</)?.[1];
    const value=String(type==='s'?strings[+v]||'':type==='inlineStr'?parseXml('<root>'+m[2]+'</root>').documentElement.textContent:type==='str' && v?parseXml('<root>'+v+'</root>').documentElement.textContent:v||'').trim();
    const address=a?.match(/^([A-Z]+)(\d+)$/);
    if(!value || !address)continue;
    const col=column(address[1]), row=Number(address[2]), end=palletMerges.get(a);
    const numbered=value.match(/^(?:пал+ет[аы]?\s*)?№\s*(\d+)(.*)$/is);
    const unknown=/^(?:б\/н(?:\s|$)|№?\s*\?$)/i.test(value);
    // Merged headers can carry a free-form name. Keep the suffix on numbered headers.
    const name=numbered ? (numbered[2].trim()?value:numbered[1]) : (end || unknown ? value : null);
    if(end && name)for(let c=col;c<=end;c++)mergedColumns.add(c);
    cells.push({a,col,row,end,name,value,selected:matchingFill[Number(attr(m[1],'s')||0)]});
  }
  // Inside a pallet grid, standalone entries such as №75 are not headers.
  for(const {a,col,row,end,name,value,selected} of cells){
    if(name && (end || !mergedColumns.has(col))){
      for(let c=col;c<=(end||col+3);c++)headers.set(c,{row,n:name});
      continue;
    }
    if(selected && !name)boxes.push({p:headers.get(col)?.row<row?headers.get(col).n:'Уточнить ('+a+')',id:label+'!'+a,raw:value});
  }
  const relPath=path.replace(/([^/]+)$/, '_rels/$1.rels');
  if(zip.file(relPath)){
    const sheetRels=await xml(relPath);
    const byAddress=new Map(boxes.map(box=>[box.id.slice(box.id.lastIndexOf('!')+1),box]));
    for(const rel of sheetRels.documentElement.children){
      if(!/\/(?:comments|threadedComment)$/i.test(rel.getAttribute('Type')))continue;
      const notesPath=new URL(rel.getAttribute('Target'),'https://xlsx.local/'+path).pathname.slice(1);
      const notes=await xml(notesPath);
      for(const note of notes.querySelectorAll('[ref]')){
        const box=byAddress.get(note.getAttribute('ref'));
        if(box){const content=note.getElementsByTagNameNS('*','text')[0]?.textContent?.trim();if(content)box.comment=[box.comment,content].filter(Boolean).join('\u000a')}
      }
    }
  }
  return boxes
}
