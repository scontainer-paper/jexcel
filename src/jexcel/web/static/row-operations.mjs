// Build a single undoable change from explicit identifiers, never display order.
const blank=v=>v===null||v===undefined||v==='';
export const keyToken=values=>JSON.stringify(values.map((v,i)=>i?Number(v):v));
export function validKey(values,count){
  const key=values.slice(0,count);
  return key.length===count&&typeof key[0]==='string'&&!blank(key[0])&&key.slice(1).every(v=>!blank(v)&&typeof v!=='boolean'&&Number.isSafeInteger(Number(v))&&Number(v)>0);
}
function descendants(sheets,sheet){
  const names=new Set([sheet.name]);
  for(let changed=true;changed;){changed=false;for(const s of sheets)if(names.has(s.parent)&&!names.has(s.name)){names.add(s.name);changed=true;}}
  return sheets.filter(s=>s!==sheet&&names.has(s.name));
}
function applyKeys(sheets,sheet,changes){
  const patches=[],mapping=new Map(),counts=new Map();
  for(const values of sheet.rows)if(validKey(values,sheet.keyCount)){const token=keyToken(values.slice(0,sheet.keyCount));counts.set(token,(counts.get(token)||0)+1);}
  for(const {row,key} of changes){
    const old=sheet.rows[row]||[];
    patches.push({sheet:sheet.name,row,cells:key?key.map((v,i)=>[i,v]):sheet.columns.map(c=>[c.index,null])});
    if(validKey(old,sheet.keyCount)&&(!key||keyToken(old.slice(0,sheet.keyCount))!==keyToken(key)))mapping.set(keyToken(old.slice(0,sheet.keyCount)),key);
  }
  for(const child of descendants(sheets,sheet))child.rows.forEach((values,row)=>{
    if(!validKey(values,sheet.keyCount))return;
    const token=keyToken(values.slice(0,sheet.keyCount));if(!mapping.has(token))return;
    if(counts.get(token)!==1)throw new Error('These identifiers occur on more than one row. Correct them before changing linked entries.');
    const key=mapping.get(token);
    patches.push({sheet:child.name,row,cells:key?key.map((v,i)=>[i,v]):child.columns.map(c=>[c.index,null])});
  });
  return patches;
}
function closeGap(sheet,removedRow){
  if(!sheet.parent)return [];
  const old=sheet.rows[removedRow]||[],n=sheet.keyCount-1;
  if(!validKey(old,sheet.keyCount))return [];
  const group=sheet.rows.map((values,row)=>({values,row})).filter(({values})=>keyToken(values.slice(0,n))===keyToken(old.slice(0,n)))
    .sort((a,b)=>Number(a.values[n])-Number(b.values[n]));
  // Delete entry removes one logical position; existing null positions stay null.
  if(!group.every(({values},i)=>validKey(values,sheet.keyCount)&&
    (sheet.nullGaps?i===0||Number(values[n])!==Number(group[i-1].values[n]):Number(values[n])===i+1)))return [];
  return group.filter(({row,values})=>row!==removedRow&&Number(values[n])>Number(old[n]))
    .map(({values,row})=>({row,key:[...values.slice(0,n),Number(values[n])-1]}));
}
function arrayState(sheets,sheet,parentKey,empty){
  const parent=sheets.find(s=>s.name===sheet.parent);if(!parent)return [];
  const row=parent.rows.findIndex(values=>validKey(values,parent.keyCount)&&keyToken(values.slice(0,parent.keyCount))===keyToken(parentKey));
  if(row<0)return [];
  const link=parent.columns.find(c=>c.kind==='link'&&c.target===sheet.name);
  const state=link&&parent.columns.find(c=>c.kind==='state'&&JSON.stringify(c.path)===JSON.stringify(link.path)&&c.choices?.includes('emptyArr'));
  if(!state)return [];
  const current=parent.rows[row][state.index];
  if(empty&&current!=='emptyArr')return [{sheet:parent.name,row,cells:[[state.index,'emptyArr']]}];
  if(!empty&&['emptyArr','null'].includes(current))return [{sheet:parent.name,row,cells:[[state.index,null]]}];
  return [];
}
export function planParent(sheets,sheet,row,chosen){
  const old=sheet.rows[row]||[],n=sheet.keyCount-1,oldParent=old.slice(0,n),changed=keyToken(oldParent)!==keyToken(chosen);
  const used=new Set(sheet.rows.filter((values,r)=>r!==row&&keyToken(values.slice(0,n))===keyToken(chosen))
    .map(values=>Number(values[n])).filter(v=>Number.isSafeInteger(v)&&v>0));
  let next=1;for(const value of used)next=Math.max(next,value+1);
  let index=Number(old[n]);if(changed||!Number.isSafeInteger(index)||index<1||used.has(index))index=next;
  const key=[...chosen,index];
  const changes=[{row,key},...(changed?closeGap(sheet,row):[])];
  const patches=applyKeys(sheets,sheet,changes);
  patches.push(...arrayState(sheets,sheet,chosen,false));
  if(changed&&validKey(old,n)&&!sheet.rows.some((values,r)=>r!==row&&validKey(values,sheet.keyCount)&&keyToken(values.slice(0,n))===keyToken(oldParent)))patches.push(...arrayState(sheets,sheet,oldParent,true));
  return patches;
}
export function planDelete(sheets,sheet,row){
  const patches=applyKeys(sheets,sheet,[{row,key:null},...closeGap(sheet,row)]),old=sheet.rows[row]||[],n=sheet.keyCount-1;
  if(sheet.parent&&validKey(old,sheet.keyCount)&&!sheet.rows.some((values,r)=>r!==row&&validKey(values,sheet.keyCount)&&keyToken(values.slice(0,n))===keyToken(old.slice(0,n))))patches.push(...arrayState(sheets,sheet,old.slice(0,n),true));
  return patches;
}
