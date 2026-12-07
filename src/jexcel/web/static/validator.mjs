/* Incremental structural feedback for explicit JExcel row keys.
 * Worksheet order and physical row order never define array positions.
 * Scope: scalar input types, complete/positive keys, duplicate keys, direct
 * parent existence, index continuity and mutually exclusive leaf alternatives.
 * The server importer performs canonical validation of every supported rule.
 */
import {decodeList} from './scalar-list.mjs';
const blank = v => v === null || v === undefined || v === '';
const numberText = /^-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?$/;
function numeric(v) {
  if (typeof v === 'string' && numberText.test(v.trim())) v = Number(v.trim());
  return typeof v === 'number' && Number.isFinite(v) ? v : null;
}
const encode = key => JSON.stringify(key);
function describe(sheet, row) {
  if (row.every(blank)) return {active:false, key:null};
  const key = row.slice(0, sheet.keyCount);
  if (typeof key[0] !== 'string' || blank(key[0])) return {active:true,key:null};
  for (let i=1;i<key.length;i++) {
    key[i]=numeric(key[i]);
    if (key[i] === null || !Number.isInteger(key[i]) || key[i]<1) return {active:true,key:null};
  }
  return {active:true,key,token:encode(key),parent:sheet.parent ? encode(key.slice(0,-1)):null};
}
function localIssues(sheet, row, info) {
  const issues=[];
  if (!info.active) return issues;
  if (!info.key) issues.push({code:'invalid_key',columns:Array.from({length:sheet.keyCount},(_,i)=>i)});
  for (const c of sheet.columns) {
    const v=row[c.index];
    if (blank(v)) continue;
    if(c.kind==='inline'){
      try{decodeList(v,c.itemKind,c.separator);}
      catch(error){issues.push({code:'cell_value',columns:[c.index],message:error.message});}
    }
    if ((c.kind==='number' && numeric(v)===null) || (c.kind==='string' && typeof v!=='string') ||
        (c.kind==='boolean' && typeof v!=='boolean' && !['true','false'].includes(String(v).toLowerCase())))
      issues.push({code:'scalar_type',columns:[c.index]});
  }
  const active=sheet.alternativeGroups.filter(group=>group.some(c=>!blank(row[c])));
  if (active.length>1) issues.push({code:'conflicting_fields',columns:active.flat()});
  return issues;
}
function add(map,key,id) {if (!map.has(key)) map.set(key,new Set());map.get(key).add(id);}
function remove(map,key,id) {const set=map.get(key);if(set){set.delete(id);if(!set.size)map.delete(key);}}

export class IncrementalValidator {
  constructor(fixture) {
    this.sheets=new Map();this.children=new Map();this.errors=new Map();
    for (const original of fixture.sheets) {
      const sheet={...original,rows:original.rows.map(r=>r.slice()),keys:new Map(),parents:new Map(),info:[]};
      this.sheets.set(sheet.name,sheet);
      if (sheet.parent) {if(!this.children.has(sheet.parent))this.children.set(sheet.parent,[]);this.children.get(sheet.parent).push(sheet.name);}
    }
    for (const s of this.sheets.values()) s.rows.forEach((row,i)=>{s.info[i]=describe(s,row);this.addIndex(s,i,s.info[i]);});
    for (const s of this.sheets.values()) s.rows.forEach((row,i)=>this.evaluate(s,i));
  }
  id(s,i) {return s.name+':'+i;}
  addIndex(s,i,x) {if(x.key){add(s.keys,x.token,i);if(s.parent)add(s.parents,x.parent,i);}}
  removeIndex(s,i,x) {if(x.key){remove(s.keys,x.token,i);if(s.parent)remove(s.parents,x.parent,i);}}
  affect(s,i,work) {work.set(this.id(s,i),[s,i]);}
  dependents(s,x,work) {
    if(!x.key)return;
    for(const i of s.keys.get(x.token)||[])this.affect(s,i,work);
    if(s.parent){const next=x.key.slice();next[next.length-1]++;for(const i of s.keys.get(encode(next))||[])this.affect(s,i,work);}
    for(const childName of this.children.get(s.name)||[]){const child=this.sheets.get(childName);for(const i of child.parents.get(x.token)||[])this.affect(child,i,work);}
  }
  evaluate(s,i) {
    const x=s.info[i],issues=localIssues(s,s.rows[i],x);
    if(x.key) {
      if(s.keys.get(x.token).size>1)issues.push({code:'duplicate_key',columns:Array.from({length:s.keyCount},(_,j)=>j)});
      if(s.parent){
        if(!this.sheets.get(s.parent).keys.has(x.parent))issues.push({code:'missing_parent',columns:Array.from({length:s.keyCount-1},(_,j)=>j)});
        const n=x.key.at(-1);
        if(!s.nullGaps&&n>1){const prev=x.key.slice();prev[prev.length-1]--;if(!s.keys.has(encode(prev)))issues.push({code:'sequence_gap',columns:[s.keyCount-1]});}
      }
    }
    const id=this.id(s,i),old=this.errors.get(id)||[];
    if(issues.length)this.errors.set(id,issues);else this.errors.delete(id);
    return JSON.stringify(old)===JSON.stringify(issues)?null:{sheet:s.name,row:s.firstRow+i,issues};
  }
  apply(patches) {
    const start=performance.now(),work=new Map(),updates=[];
    // Merge a pasted block into one transaction, including repeated edits to a row.
    const pending=new Map();
    for(const p of patches){const s=this.sheets.get(p.sheet),id=this.id(s,p.row);if(!pending.has(id))pending.set(id,{s,i:p.row,row:s.rows[p.row]?.slice()||Array(s.columns.length).fill(null)});const u=pending.get(id);for(const [c,v] of p.cells)u.row[c]=v;}
    for(const u of pending.values()){
      const old=u.s.info[u.i]||{active:false,key:null},next=describe(u.s,u.row),keyChanged=old.token!==next.token;
      this.affect(u.s,u.i,work);
      if(keyChanged){this.dependents(u.s,old,work);this.removeIndex(u.s,u.i,old);}
      updates.push({...u,old,next,keyChanged});
    }
    for(const u of updates){u.s.rows[u.i]=u.row;u.s.info[u.i]=u.next;if(u.keyChanged)this.addIndex(u.s,u.i,u.next);}
    for(const u of updates)if(u.keyChanged){this.dependents(u.s,u.old,work);this.dependents(u.s,u.next,work);}
    const changes=[];
    for(const [s,i] of work.values()){const result=this.evaluate(s,i);if(result)changes.push(result);}
    return {engineMs:performance.now()-start,checkedRows:work.size,changedRows:updates.length,errorRows:this.errors.size,changes};
  }
  snapshot(){return [...this.errors].sort(([a],[b])=>a.localeCompare(b));}
  fixture(){return {sheets:[...this.sheets.values()].map(s=>({...s,keys:undefined,parents:undefined,info:undefined}))};}
}

// Full-scan reference: rebuild occurrence counts from all rows each time.
// Structural checks are evaluated independently of incremental dependency tracking.
export function fullValidate(fixture) {
  const tables=fixture.sheets.map(s=>({s,info:s.rows.map(r=>describe(s,r)),counts:new Map()}));
  const lookup=new Map(tables.map(t=>[t.s.name,t]));
  for(const t of tables)for(const x of t.info)if(x.key)t.counts.set(x.token,(t.counts.get(x.token)||0)+1);
  const errors=[];
  for(const t of tables)t.s.rows.forEach((r,i)=>{
    const x=t.info[i],issues=localIssues(t.s,r,x);
    if(x.key){
      if(t.counts.get(x.token)>1)issues.push({code:'duplicate_key',columns:Array.from({length:t.s.keyCount},(_,j)=>j)});
      if(t.s.parent){
        if(!lookup.get(t.s.parent).counts.has(encode(x.key.slice(0,-1))))issues.push({code:'missing_parent',columns:Array.from({length:t.s.keyCount-1},(_,j)=>j)});
        if(!t.s.nullGaps && x.key.at(-1)>1 && !t.counts.has(encode([...x.key.slice(0,-1),x.key.at(-1)-1])))issues.push({code:'sequence_gap',columns:[t.s.keyCount-1]});
      }
    }
    if(issues.length)errors.push([t.s.name+':'+i,issues]);
  });
  return errors.sort(([a],[b])=>a.localeCompare(b));
}
