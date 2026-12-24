// Read ZIP central directory; DOCX entries are stored or deflate compressed.
export async function openZip(buffer){
 const u=new Uint8Array(buffer), d=new DataView(buffer);let e=-1;
 for(let i=u.length-22;i>=Math.max(0,u.length-65557);i--)if(d.getUint32(i,true)===0x06054b50){e=i;break}
 if(e<0)throw Error('El archivo Word no es un DOCX válido.');
 const count=d.getUint16(e+10,true), entries=new Map();let p=d.getUint32(e+16,true);
 if(count>10000)throw Error('Documento demasiado complejo.');
 for(let i=0;i<count;i++){
 if(p+46>u.length||d.getUint32(p,true)!==0x02014b50)throw Error('Archivo Word dañado.');
 const method=d.getUint16(p+10,true),compressed=d.getUint32(p+20,true),size=d.getUint32(p+24,true),nl=d.getUint16(p+28,true),xl=d.getUint16(p+30,true),cl=d.getUint16(p+32,true),off=d.getUint32(p+42,true);
 const name=new TextDecoder().decode(u.slice(p+46,p+46+nl));entries.set(name,{method,compressed,size,off});p+=46+nl+xl+cl;
 }
 return {async get(name){const item=entries.get(name);if(!item)return null;
 const {method,compressed,size,off}=item;if(size>64*1024*1024||off+30>u.length||d.getUint32(off,true)!==0x04034b50)throw Error('Entrada Word no compatible.');
 const start=off+30+d.getUint16(off+26,true)+d.getUint16(off+28,true);if(start+compressed>u.length)throw Error('Archivo Word incompleto.');
 const bytes=u.slice(start,start+compressed);if(method===0)return bytes;if(method!==8)throw Error('Compresión ZIP no compatible.');
 const reader=new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();let chunks=[],n=0;
 while(true){const {done,value}=await reader.read();if(done)break;n+=value.length;if(n>size||n>64*1024*1024){await reader.cancel();throw Error('Entrada Word demasiado grande.')}chunks.push(value)}
 if(n!==size)throw Error('Entrada Word incompleta.');let result=new Uint8Array(n),pos=0;for(const c of chunks){result.set(c,pos);pos+=c.length}return result;
 },async text(name){const b=await this.get(name);return b?new TextDecoder().decode(b):null}};
}
const xml=s=>{const doc=new DOMParser().parseFromString(s,'application/xml');if(doc.querySelector('parsererror'))throw Error('XML inválido.');return doc};
const children=(el,name)=>Array.from(el?.children||[]).filter(x=>x.localName===name);
const one=(el,name)=>children(el,name)[0];
const descendants=(el,name)=>Array.from(el?.getElementsByTagNameNS('*',name)||[]);
const att=(el,name)=>Array.from(el?.attributes||[]).find(a=>a.localName===name)?.value;
const pathResolve=(base,target)=>{const parts=(base+'/'+target).split('/'),out=[];for(const p of parts){if(p==='..')out.pop();else if(p&&p!=='.')out.push(p)}return out.join('/')};
const bool=(el,name)=>{const x=one(el,name);return !!x&&!['0','false','off'].includes(att(x,'val'))};
const esc=s=>s.replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
export async function readDocx(buffer){
 const zip=await openZip(buffer), document=await zip.text('word/document.xml');if(!document)throw Error('No se encuentra el contenido de Word.');
 const doc=xml(document), body=descendants(doc,'body')[0],styles=new Map(),rels=new Map(),images=new Map(),lists=new Map(),numMap=new Map(),counts=new Map();
 const s=await zip.text('word/styles.xml');if(s)for(const st of descendants(xml(s),'style'))styles.set(att(st,'styleId'),{name:att(one(st,'name'),'val')||'',outline:att(one(one(st,'pPr'),'outlineLvl'),'val'),bold:bool(one(st,'rPr'),'b')});
 const r=await zip.text('word/_rels/document.xml.rels');if(r)for(const rel of descendants(xml(r),'Relationship'))if(att(rel,'TargetMode')!=='External')rels.set(att(rel,'Id'),pathResolve('word',att(rel,'Target')||''));
 const n=await zip.text('word/numbering.xml');if(n){const x=xml(n);for(const a of descendants(x,'abstractNum'))for(const lvl of children(a,'lvl'))lists.set(att(a,'abstractNumId')+':'+att(lvl,'ilvl'),{fmt:att(one(lvl,'numFmt'),'val'),text:att(one(lvl,'lvlText'),'val'),start:Number(att(one(lvl,'start'),'val')||1)});for(const num of descendants(x,'num'))numMap.set(att(num,'numId'),att(one(num,'abstractNumId'),'val'))}
 async function imageFor(id){if(images.has(id))return images.get(id);const path=rels.get(id)||'', ext=path.split('.').pop().toLowerCase(),mime={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',webp:'image/webp'}[ext];if(!mime)return '';const b=await zip.get(path);if(!b||b.length>12*1024*1024)return '';const url=await new Promise((res,rej)=>{const f=new FileReader();f.onload=()=>res(f.result);f.onerror=rej;f.readAsDataURL(new Blob([b],{type:mime}))});images.set(id,url);return url}
 async function run(el){const props=one(el,'rPr');let str='';for(const ch of el.children){switch(ch.localName){case 't':str+=esc(ch.textContent);break;case 'tab':str+='    ';break;case 'br':case 'cr':str+='<br>';break;case 'noBreakHyphen':str+='‑';break;case 'drawing':case 'pict':for(const b of descendants(ch,'blip')){const uri=await imageFor(att(b,'embed'));if(uri)str+='<img src="'+uri+'" alt="Imagen del documento">'}break}}
 if(bool(props,'b'))str='<strong>'+str+'</strong>';if(bool(props,'i'))str='<em>'+str+'</em>';if(one(props,'u')&&att(one(props,'u'),'val')!=='none')str='<u>'+str+'</u>';if(bool(props,'strike'))str='<s>'+str+'</s>';
 const color=att(one(props,'color'),'val'),highlight=att(one(props,'highlight'),'val'),shade=att(one(props,'shd'),'fill'),size=Number(att(one(props,'sz'),'val')),font=att(one(props,'rFonts'),'ascii')||att(one(props,'rFonts'),'hAnsi')||'';const palette={yellow:'#ffff00',green:'#00ff00',cyan:'#00ffff',magenta:'#ff00ff',blue:'#4a80ff',red:'#ff5555',darkBlue:'#000080',darkCyan:'#008080',darkGreen:'#008000',darkMagenta:'#800080',darkRed:'#800000',darkYellow:'#808000',darkGray:'#808080',lightGray:'#d3d3d3',black:'#000000',white:'#ffffff'};const fill=palette[highlight]||(/^[0-9a-f]{6}$/i.test(shade||'')?'#'+shade:'');let css='',cls=[];if(/^[0-9a-f]{6}$/i.test(color||'')&&color.toUpperCase()!=='000000'){cls.push('source-ink');css+='--source-ink:#'+color+';'}if(fill){cls.push('source-shade');css+='--source-shade:'+fill+';';const vals=fill.slice(1).match(/../g).map(x=>parseInt(x,16));css+='--source-shade-ink:'+(.299*vals[0]+.587*vals[1]+.114*vals[2]>145?'#172634':'#ffffff')+';'}if(size>=12&&size<=160){cls.push('source-size');css+='--source-size:'+Math.max(.55,Math.min(3,size/22)).toFixed(2)+';'}if(/^[\p{L}\p{N} ._-]{1,60}$/u.test(font)){cls.push('source-font');css+='--source-font:&quot;'+esc(font)+'&quot;;'}return css?'<span class="'+cls.join(' ')+'" style="'+css+'">'+str+'</span>':str}
 let index=0;const outline=[];
 async function para(p,inTable=false){
 const props=one(p,'pPr'),styleid=att(one(props,'pStyle'),'val')||'',st=styles.get(styleid)||{}, plain=descendants(p,'t').map(x=>x.textContent).join('').trim();let html='';
 for(const el of p.children){if(el.localName==='r')html+=await run(el);else if(['hyperlink','smartTag','sdt','ins'].includes(el.localName))for(const rr of descendants(el,'r'))html+=await run(rr)}
 if(!html) return '<p><br></p>';
 const num=one(props,'numPr');if(num){const id=att(one(num,'numId'),'val'),level=att(one(num,'ilvl'),'val')||'0',l=lists.get(numMap.get(id)+':'+level);if(l){let prefix='•';if(l.fmt!=='bullet'){const key=id+':'+level;let count=counts.has(key)?counts.get(key)+1:l.start;counts.set(key,count);prefix=l.fmt==='lowerLetter'?String.fromCharCode(96+((count-1)%26)+1)+'.':l.fmt==='upperLetter'?String.fromCharCode(64+((count-1)%26)+1)+'.':count+'.'}html=esc(prefix)+' '+html}}
 let level=0;const m=(styleid+' '+(st.name||'')).match(/(?:heading|t[ií]tulo)\s*([1-9])/i);if(m)level=Math.min(4,+m[1]+1);else if(st.outline!==undefined)level=Math.min(4,Number(st.outline)+2);else if(/^(title|t[ií]tulo)$/i.test(st.name||styleid))level=1;else if(plain.length>4&&plain.length<200&&(/^(?:[IVXLCDM]+\.|[A-Z]\.|\d+\.)\s+\S/.test(plain)||plain===plain.toUpperCase()&&/[A-ZÁÉÍÓÚÑ]{4}/.test(plain)))level=2;
 const align=att(one(props,'jc'),'val'),shade=att(one(props,'shd'),'fill');let cssValue=['center','right','left','both'].includes(align)?'text-align:'+(align==='both'?'justify':align)+';':'';if(/^[0-9a-f]{6}$/i.test(shade||''))cssValue+='--source-paragraph-bg:#'+shade+';';const css=cssValue?' style="'+cssValue+'"':'';
 if(level&&!inTable&&plain){const id='h'+(++index);outline.push({id,label:plain,level});return '<h'+level+' id="'+id+'"'+css+'>'+html+'</h'+level+'>'}
 return '<p'+css+'>'+html+'</p>';
 }
 let content='';for(const e of body?.children||[]){if(e.localName==='p')content+=await para(e);else if(e.localName==='tbl'){content+='<table>';for(const tr of children(e,'tr')){content+='<tr>';for(const tc of children(tr,'tc')){const span=Math.min(30,Math.max(1,Number(att(one(one(tc,'tcPr'),'gridSpan'),'val')||1)));content+='<td colspan="'+span+'">';for(const p of children(tc,'p'))content+=await para(p,true);content+='</td>'}content+='</tr>'}content+='</table>'}else if(e.localName==='sdt')for(const p of descendants(e,'p'))content+=await para(p)}
 const sourceBackground=att(descendants(doc,'background')[0],'color');return {html:content||'<p>El documento no contiene texto compatible.</p>',outline,sourceBackground:/^[0-9a-f]{6}$/i.test(sourceBackground||'')?'#'+sourceBackground:null};
}
