// Đọc dữ liệu phiếu CSHHL từ file Excel (sheet "data", cột A) – dùng chung cho form.html và index.html
async function readX(file){
 if(!window.JSZip)throw new Error('nozip');
 const z=await JSZip.loadAsync(await file.arrayBuffer()),P=s=>new DOMParser().parseFromString(s,'application/xml'),M='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
 const wb=P(await z.file('xl/workbook.xml').async('string')),sh=[...wb.getElementsByTagNameNS(M,'sheet')].find(x=>x.getAttribute('name')==='data');if(!sh)throw new Error('nodata');
 const rid=sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||sh.getAttribute('r:id');
 const rel=[...P(await z.file('xl/_rels/workbook.xml.rels').async('string')).getElementsByTagName('Relationship')].find(x=>x.getAttribute('Id')===rid);
 let tg=rel.getAttribute('Target').replace(/^\//,'');if(!tg.startsWith('xl/'))tg='xl/'+tg;
 const ssF=z.file('xl/sharedStrings.xml'),SS=ssF?[...P(await ssF.async('string')).getElementsByTagNameNS(M,'si')].map(si=>[...si.getElementsByTagNameNS(M,'t')].map(t=>t.textContent).join('')):[];
 const ws=P(await z.file(tg).async('string')),out=[];
 [...ws.getElementsByTagNameNS(M,'c')].filter(c=>/^A\d+$/.test(c.getAttribute('r')||'')).sort((a,b)=>+a.getAttribute('r').slice(1)-+b.getAttribute('r').slice(1)).forEach(c=>{const t=c.getAttribute('t');
  if(t==='s')out.push(SS[+c.getElementsByTagNameNS(M,'v')[0].textContent]||'');else if(t==='inlineStr')out.push([...c.getElementsByTagNameNS(M,'t')].map(x=>x.textContent).join(''));else{const v=c.getElementsByTagNameNS(M,'v')[0];out.push(v?v.textContent:'')}});
 return out.join('')}
// Đọc file Excel phản hồi tải từ Microsoft Forms: sheet đầu tiên, dòng 1 là tiêu đề cột
async function readSheetRows(file){
 if(!window.JSZip)throw new Error('nozip');
 const z=await JSZip.loadAsync(await file.arrayBuffer()),P=s=>new DOMParser().parseFromString(s,'application/xml'),M='http://schemas.openxmlformats.org/spreadsheetml/2006/main',RN='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 const wb=P(await z.file('xl/workbook.xml').async('string')),sh=wb.getElementsByTagNameNS(M,'sheet')[0],rid=sh.getAttributeNS(RN,'id')||sh.getAttribute('r:id');
 const rel=[...P(await z.file('xl/_rels/workbook.xml.rels').async('string')).getElementsByTagName('Relationship')].find(x=>x.getAttribute('Id')===rid);
 let tg=rel.getAttribute('Target').replace(/^\//,'');if(!tg.startsWith('xl/'))tg='xl/'+tg;
 const ssF=z.file('xl/sharedStrings.xml'),SS=ssF?[...P(await ssF.async('string')).getElementsByTagNameNS(M,'si')].map(si=>[...si.getElementsByTagNameNS(M,'t')].map(t=>t.textContent).join('')):[];
 const col=r=>{let n=0;for(const ch of r.replace(/\d+$/,''))n=n*26+ch.charCodeAt(0)-64;return n-1};
 const rows=[];[...P(await z.file(tg).async('string')).getElementsByTagNameNS(M,'row')].forEach(rw=>{const a=[];[...rw.getElementsByTagNameNS(M,'c')].forEach(c=>{const t=c.getAttribute('t'),i=col(c.getAttribute('r')||'A');let v='';
  if(t==='s')v=SS[+c.getElementsByTagNameNS(M,'v')[0]?.textContent]||'';else if(t==='inlineStr')v=[...c.getElementsByTagNameNS(M,'t')].map(x=>x.textContent).join('');else v=c.getElementsByTagNameNS(M,'v')[0]?.textContent||'';a[i]=v});rows.push(a)});
 return rows}
