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
