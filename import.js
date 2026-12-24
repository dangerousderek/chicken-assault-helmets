export function parseCSV(s){
 const rows=[];let row=[],v='',quote=false;s=s.replace(/^\uFEFF/,'');
 for(let i=0;i<s.length;i++){const c=s[i];if(c==='"'){if(quote&&s[i+1]==='"'){v+='"';i++}else quote=!quote}
 else if(!quote&&c===','){row.push(v);v=''}else if(!quote&&(c==='\r'||c==='\n')){if(c==='\r'&&s[i+1]==='\n')i++;row.push(v);rows.push(row);row=[];v=''}else v+=c}
 if(v||row.length){row.push(v);rows.push(row)}return rows;
}
export function tableToDeck(rows,name){
 const key=s=>String(s??'').trim().toLowerCase();
 let hi=rows.findIndex(r=>r.some(c=>/^(card type|type|color|colour)$/.test(key(c)))&&r.some(c=>/wording|^text$|^card text$|^prompt$|^card$/.test(key(c))));
 if(hi<0)throw Error('Could not find a Type and Card wording header. Use the Inventory sheet or a CSV with type,text columns.');
 const h=rows[hi].map(key),t=h.findIndex(c=>/^(card type|type|color|colour)$/.test(c)),w=h.findIndex(c=>/wording|^text$|^card text$|^prompt$|^card$/.test(c)),r=h.findIndex(c=>/^(recommendation|removal recommendation)$/.test(c));
 const prompts=[],responses=[];let excluded=0,pictures=0;for(const row of rows.slice(hi+1)){
 const type=key(row[t]),text=String(row[w]??'').trim();
 if(!text)continue;if(r>=0&&/^(remove|discard)/i.test(row[r]??'')){excluded++;continue}
 if(/^(\[.*(picture|photo|image).*\]|\[uncaptioned)/i.test(text)){pictures++;continue}
 if(/black|prompt|question/.test(type))prompts.push(text);else if(/white|answer|response/.test(type))responses.push(text)
 }
 if(!prompts.length||responses.length<3)throw Error('The selected file needs prompts and at least 3 responses.');
 return {id:crypto.randomUUID(),name,prompts,responses,excluded,pictures};
}
function xml(s){const doc=new DOMParser().parseFromString(s,'application/xml');if(doc.querySelector('parsererror'))throw Error('Invalid workbook XML');return doc}
const tags=(n,t)=>Array.from(n.getElementsByTagNameNS('*',t));
async function unzip(ab){
 const d=new DataView(ab),b=new Uint8Array(ab);let p=b.length-22;
 for(;p>=Math.max(0,b.length-65557);p--)if(d.getUint32(p,true)===0x06054b50)break;
 if(p<0||d.getUint32(p,true)!==0x06054b50)throw Error('Invalid Excel file');
 const total=d.getUint16(p+10,true);let off=d.getUint32(p+16,true);const files=new Map(),dec=new TextDecoder();
 for(let i=0;i<total;i++){if(d.getUint32(off,true)!==0x02014b50)throw Error('Invalid ZIP directory');const method=d.getUint16(off+10,true),size=d.getUint32(off+20,true),length=d.getUint16(off+28,true),extra=d.getUint16(off+30,true),comment=d.getUint16(off+32,true),local=d.getUint32(off+42,true),name=dec.decode(b.slice(off+46,off+46+length));const start=local+30+d.getUint16(local+26,true)+d.getUint16(local+28,true);files.set(name,{method,data:b.slice(start,start+size)});off+=46+length+extra+comment}
 return async function get(n){const f=files.get(n);if(!f)return null;if(f.method===0)return dec.decode(f.data);if(f.method!==8)throw Error('Unsupported workbook compression');return await new Response(new Blob([f.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text()}
}
export async function xlsxRows(ab){
 const get=await unzip(ab),wb=xml(await get('xl/workbook.xml')),rel=xml(await get('xl/_rels/workbook.xml.rels'));
 const sheets=tags(wb,'sheet'),sheet=sheets.find(s=>s.getAttribute('name')==='Inventory')||sheets[0];const id=sheet.getAttribute('r:id')||sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');const target=tags(rel,'Relationship').find(r=>r.getAttribute('Id')===id)?.getAttribute('Target');if(!target)throw Error('Workbook sheet missing');
 const path=target.startsWith('/')?target.slice(1):'xl/'+target;
 const st=await get('xl/sharedStrings.xml');const strings=st?tags(xml(st),'si').map(si=>tags(si,'t').map(t=>t.textContent).join('')):[];
 const doc=xml(await get(path)),rows=[];
 for(const r of tags(doc,'row')){const line=[];for(const c of tags(r,'c')){let n=0;for(const ch of c.getAttribute('r').match(/^[A-Z]+/)[0])n=n*26+ch.charCodeAt(0)-64;let val=tags(c,'v')[0]?.textContent??'';if(c.getAttribute('t')==='s')val=strings[+val]??'';else if(c.getAttribute('t')==='inlineStr')val=tags(c,'t').map(t=>t.textContent).join('');line[n-1]=val}rows.push(Array.from(line,v=>v??''))}return rows
}
export async function readDeck(file){let name=file.name.replace(/\.[^.]+$/,''); if(/\.xlsx$/i.test(file.name))return tableToDeck(await xlsxRows(await file.arrayBuffer()),name);if(/\.csv$/i.test(file.name))return tableToDeck(parseCSV(await file.text()),name);if(/\.json$/i.test(file.name)){const d=JSON.parse(await file.text());if(!Array.isArray(d.prompts)||!Array.isArray(d.responses)||!d.prompts.every(x=>typeof x==='string')||!d.responses.every(x=>typeof x==='string')||!d.prompts.length||d.responses.length<3)throw Error('JSON should include prompts and responses arrays.');return {id:crypto.randomUUID(),name:d.name||name,prompts:d.prompts,responses:d.responses}}throw Error('Choose an .xlsx, .csv or .json file.')}
