const colorAliases = new Map([
  ['т/з','темно-зеленый'], ['т-зел','темно-зеленый'], ['т-зеленый','темно-зеленый'],
  ['темно-зел','темно-зеленый'], ['темнозеленый','темно-зеленый'],
  ['пудровый','пудра'], ['пудровая','пудра'], ['лавандовый','лаванда'], ['лавандовая','лаванда'],
  ['т/с','темно-синий'], ['с/с','светло-серый'],
  ['с/б','светло-бежевый'], ['т/б','темно-бежевый'],
  ['бел','белый'], ['крас','красный'], ['мол','молочный'],
  ['роз','розовый'], ['чер','черный'], ['черное','черный'],
  ['синие','синий'], ['голубые','голубой'],
  ['фисташка','фисташковый'],
  ['коринчевый','коричневый'],
]);

const warehouseProducts = {
  'квж№1':'21_К_Вельвет',
  'квж№2':'29_К_Вельвет№2',
  'кзж№1':'216_К_Замша_№1',
  'кбж№1':'211_КБрюки_жилет',
  'твид№2':'227_К_Твид_№2',
  'влк':'24_К_Велюр',
  'квж_пю':'218_К_Вельвет_ПЮ',
  'б№5':'1_Б_№5_Теплые',
  'спорт':'228_К_спорт',
};
const productAliasKey=value=>norm(value).replace(/\s*№\s*/g,'№').replace(/^п\s*(?:[№_-]\s*)?4$/,'п4');
function mappedProduct(product) {
  const key=productAliasKey(product);
  return catalogIndex.aliases.get(key) || product;
}

function colorKey(value, product) {
  let color = norm(value).replace(/[‐‑–—.]+/g,'-').replace(/-+$/,'');
  const stripe = /(?:[\s_*-]+[пp]|[\s_-]+в[\s_-]+пол(?:ос|со)ку)$/u;
  const striped = stripe.test(color);
  color = color.replace(stripe,'').replace(/\s*\/\s*/g,'/').replace(/[\s_-]+/g,'-');
  color = colorAliases.get(color) || color;
  if(productAliasKey(product)==='п4' && color==='темно-розовый')color='пудра';
  return color + (striped ? '_п' : '');
}

function decode(raw) {
  let product='', color='', pending=false;
  const items=[];
  const add=(size='',qty=0)=>items.push({product,color,size,qty,barcode:size?catalogIndex.lookup(mappedProduct(product),color,size):''});
  const setColor=value=>{if(pending)add();color=value;pending=true};
  const quantityPattern=/^(\d+(?:\s*[-–/]\s*\d+)?)\s*[рp]?\s*[-–—]\s*(\d+)\s*(?:шт\.?)?$/i;
  function consume(line){
    const quantity=line.match(quantityPattern);
    if(quantity){add(quantity[1],Number(quantity[2]));pending=false;return}
    const inline=line.match(/^(.+?)\s+(\d+\s*[рp]?\s*[-–—]\s*\d+\s*(?:шт\.?)?)$/i);
    if(inline){setColor(inline[1]);consume(inline[2]);return}
    setColor(line);
  }
  for(const line of raw.split(/[\r\n;]+/).map(s=>s.trim().replace(/\s*\(микс[^)]*\)/ig,'').trim()).filter(Boolean)){
    if(/^микс(?:\s+с\s+комментарием)?$/i.test(line))continue;
    const words=line.split(/\s+/);
    let head='';
    for(let count=words.length;count>0;count--){
      const key=productAliasKey(words.slice(0,count).join(' '));
      if(catalogIndex.names.has(key)){head=words.splice(0,count).join(' ');break}
    }
    if(!product&&!head&&words.length>1&&/^[а-я]+(?:№\d+|\d+)$/i.test(words[0]))head=words.shift();
    if(head){
      if(pending)add();product=head;color='';pending=false;
      if(words.length)consume(words.join(' '));
      continue;
    }
    if(!product){product=line;continue}
    consume(line);
  }
  if(pending||!items.length)add();
  return items;
}

function validItem(item){return catalogIndex.barcodes.has(item.barcode)&&Number.isSafeInteger(item.qty)&&item.qty>0}
function canConfirm(box){return box.items.length>0 && box.items.every(validItem)}
function needsCheck(box){return box.manual||!canConfirm(box)}
let showReady=false;
function reviewContents(){
  const incomplete=boxes.filter(needsCheck).length;
  const controls='<div class="actions"><button id="assembly">'+(assemblyBoxCodes?'Скачать сборочный со ШК':'Скачать сборочный XLSX')+'</button><button id="share">Создать ссылку на таблицу</button><button id="direct">Скачать Template</button></div><div id="linkout"></div>';
  const html=boxes.map((b,i)=>{
    if(!showReady&&!needsCheck(b))return '';
    const rows=b.items.map((x,j)=>{
      const product=mappedProduct(x.product);
      const choices=db.catalog.filter(v=>productAliasKey(v.product)===productAliasKey(product)&&colorKey(v.color,v.product)===colorKey(x.color,product)).sort((a,b)=>String(a.size).localeCompare(String(b.size),'ru',{numeric:true}));
      const attrs=' data-b="'+i+'" data-j="'+j+'" ';
      const options=[{barcode:'',label:'Выберите размер и баркод'},...choices.map(v=>({barcode:v.barcode,label:v.size+' — '+v.barcode}))];
      if(x.barcode&&!options.some(v=>v.barcode===x.barcode))options.push({barcode:x.barcode,label:x.barcode});
      const current=options.find(v=>v.barcode===x.barcode)||options[0];
      const picker=choices.length?'<details class="fill-dropdown barcode-picker"><summary><span>'+esc(current.label)+'</span></summary><div class="fill-palette barcode-options" role="group" aria-label="Размер и баркод">'+options.map(v=>'<button type="button" data-pick-barcode="'+esc(v.barcode)+'" aria-pressed="'+(v.barcode===x.barcode)+'">'+esc(v.label)+'</button>').join('')+'</div></details>':'';
      return '<div class="mix-row"><strong>'+esc([x.product,x.color,x.size].filter(Boolean).join(' · '))+'</strong>'+picker+'<label>Баркод<input list="codes" '+attrs+'data-k="barcode" value="'+esc(x.barcode)+'"></label><label>Количество<input type="number" min="1" step="1" '+attrs+'data-k="qty" value="'+(x.qty||'')+'"></label>'+(b.items.length>1?'<button class="minor" data-remove="'+i+','+j+'">Убрать позицию</button>':'')+'</div>';
    }).join('');
    return '<details '+(needsCheck(b)?'open':'')+'><summary><strong>Палета '+esc(palletCaption(b.p))+' · коробка '+(i+1)+'</strong> <span class="box-caption">· '+esc(b.raw.replace(/\n/g,' · '))+'</span>'+'</summary>'+(b.manual?'<p>'+(b.comment?'Указан микс с комментарием. ':b.incomplete?'В ячейке нет полного состава. Проверьте комментарий в расстановке. ':'')+'Укажите содержимое коробки вручную.</p>':'')+(b.comment?'<pre>'+esc(b.comment)+'</pre>':'')+rows+'<div class="actions"><button class="minor" data-add="'+i+'">Добавить позицию</button><button data-confirm="'+i+'" '+(canConfirm(b)?'':'disabled')+'>Подтвердить коробку</button></div></details>';
  }).join('');
  const host=$('review');
  host.innerHTML='<h2>Проверка сборки</h2><p>Всего коробок: '+boxes.length+' · Готово: '+(boxes.length-incomplete)+' · Требуют проверки: '+incomplete+'</p><button class="minor" id="showReady">'+(showReady?'Скрыть готовые':'Показать готовые')+'</button>'+controls+'<datalist id="codes"></datalist>'+html;
  $('showReady').onclick=()=>{showReady=!showReady;review()};
  host.onfocusin=e=>{if(e.target.matches('input[list="codes"]')&&!$('codes').children.length)$('codes').innerHTML=db.catalog.map(v=>'<option value="'+esc(v.barcode)+'">'+esc([v.product,v.color,v.size].join(' · '))+'</option>').join('')};
  host.oninput=e=>{const d=e.target.dataset;if(!d.k)return;const box=boxes[d.b],item=box.items[d.j];item[d.k]=d.k==='qty'?Number(e.target.value):e.target.value.trim();box.manual=true;
    if(d.k==='barcode'){
      const row=e.target.closest('.mix-row');
      const picker=row.querySelector('.barcode-picker');
      if(picker){
        const options=Array.from(picker.querySelectorAll('button'));
        options.forEach(option=>option.setAttribute('aria-pressed',option.dataset.pickBarcode===item.barcode));
        const selected=options.find(option=>option.dataset.pickBarcode===item.barcode);
        picker.querySelector('summary span').textContent=selected?.textContent || item.barcode;
      }
      const found=catalogIndex.barcodes.get(item.barcode);
      if(found)item.size=found.size;
    }
    e.target.closest('details').querySelector('[data-confirm]').disabled=!canConfirm(box);
    resetAssemblyBoxCodes();
    saveDraft();
  };
  host.onfocusout=e=>{
    const picker=e.target.closest('.barcode-picker');
    if(picker && !picker.contains(e.relatedTarget))picker.open=false;
  };
  host.onkeydown=e=>{
    const picker=e.target.closest('.barcode-picker');
    if(!picker)return;
    const summary=picker.querySelector('summary');
    if(e.key==='Escape' && picker.open){
      e.preventDefault();picker.open=false;summary.focus();return;
    }
    if(!['ArrowDown','ArrowUp','Home','End'].includes(e.key))return;
    e.preventDefault();
    picker.open=true;
    const options=Array.from(picker.querySelectorAll('button'));
    const index=options.indexOf(e.target);
    const next=e.key==='Home'?0:e.key==='End'?options.length-1:
      e.key==='ArrowDown'?Math.min(index+1,options.length-1):index<0?options.length-1:Math.max(index-1,0);
    options[next].focus();
  };
  host.onclick=e=>{const d=e.target.dataset;
    if(d.pickBarcode!==undefined){
      const picker=e.target.closest('.barcode-picker');
      const input=picker.closest('.mix-row').querySelector('[data-k="barcode"]');
      input.value=d.pickBarcode;
      input.dispatchEvent(new Event('input',{bubbles:true}));
      picker.open=false;
      picker.querySelector('summary').focus();
    }
    if(d.add!==undefined){const b=boxes[d.add],last=b.items.at(-1);b.items.push({...last,size:'',qty:0,barcode:''});b.manual=true;resetAssemblyBoxCodes();review();saveDraft()}
    if(d.remove!==undefined){const [i,j]=d.remove.split(',');boxes[i].items.splice(+j,1);boxes[i].manual=true;resetAssemblyBoxCodes();review();saveDraft()}
    if(d.confirm!==undefined){const b=boxes[d.confirm];if(!canConfirm(b)){msg('Проверьте баркоды и количество в коробке '+(+d.confirm+1));return}b.manual=false;msg('');review();saveDraft()}
  };
}

document.addEventListener('pointerdown',e=>{
  document.querySelectorAll('.barcode-picker[open]').forEach(picker=>{
    if(!picker.contains(e.target))picker.open=false;
  });
});
