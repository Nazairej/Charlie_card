/* Card storage. Cards are kept in this phone's built-in database (IndexedDB). */
window.CardStore=(()=>{
  // Built-in database: IndexedDB on this phone, with an in-memory copy for instant lookups.
  let cards=new Map(),subs=[],dbp=null;
  const open=()=>dbp||(dbp=new Promise((res,rej)=>{const r=indexedDB.open('charlie-cards',1);r.onupgradeneeded=()=>r.result.createObjectStore('cards',{keyPath:'id'});r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)}));
  const tx=async(mode,fn)=>{const db=await open();return new Promise((res,rej)=>{const t=db.transaction('cards',mode),st=t.objectStore('cards'),out=fn(st);t.oncomplete=()=>res(out&&out.result);t.onerror=()=>rej(t.error)})};
  const ready=tx('readonly',st=>st.getAll()).then(list=>{for(const c of list||[])cards.set(c.id,c);subs.forEach(f=>f())}).catch(e=>console.warn('db',e));
  try{navigator.storage?.persist?.()}catch(e){}
  return{
    label:'saved on this phone',canExport:true,ready,
    all:()=>[...cards.values()],get:id=>cards.get(id),
    add:async c=>{await tx('readwrite',st=>st.put(c));cards.set(c.id,c);subs.forEach(f=>f())},
    onChange:f=>subs.push(f),
    exportXlsx:async()=>{
      if(!window.XLSX)await new Promise((r,j)=>{const s=document.createElement('script');s.src='xlsx.full.min.js';s.onload=r;s.onerror=j;document.head.append(s)});
      const d2=(s,m)=>{if(!s)return'';const[y,mo,d]=s.split('-');return new Date(Date.UTC(+y,+mo-1,m?1:+d))};
      const rows=[...cards.values()].sort((a,b)=>a.id.localeCompare(b.id)).map(c=>({'Delivery Date':d2(c.del),'Card #':c.num,'Type':c.type,'Location':c.loc,'Expiration Date':d2(c.exp,1)}));
      const ws=XLSX.utils.json_to_sheet(rows,{cellDates:true,dateNF:'m/d/yyyy'}),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Production');
      const t=new Date(),name='Charlie Cards Scanned '+t.getFullYear()+'-'+String(t.getMonth()+1).padStart(2,'0')+'-'+String(t.getDate()).padStart(2,'0')+'.xlsx';
      const file=new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
      try{if(navigator.canShare?.({files:[file]})){await navigator.share({files:[file]});return}}catch(e){if(e.name==='AbortError')return}
      const a=document.createElement('a');a.href=URL.createObjectURL(file);a.download=name;a.click();
    }
  };
})();
