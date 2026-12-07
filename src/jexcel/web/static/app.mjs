import {presentErrors,sheetLabel,columnLabel} from './feedback.mjs';
import {planParent,planDelete} from './row-operations.mjs';

// Keep saved workbooks available after the application rename.
for(const key of Object.keys(localStorage)){
  if(key.startsWith('dcexcel.')){
    const renamed='jexcel.'+key.slice('dcexcel.'.length);
    if(localStorage.getItem(renamed)===null)localStorage.setItem(renamed,localStorage.getItem(key));
    localStorage.removeItem(key);
  }
}

const $ = id => document.getElementById(id);
const blank = v => v === null || v === undefined || v === '';
const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const EXAMPLE = {title:'Research records',type:'object',properties:{
  name:{type:'string',minLength:1},
  category:{type:'string',enum:['Sample','Simulation','Reference']},
  runs:{type:'array',minItems:1,items:{type:'object',properties:{
    settings:{type:'object',properties:{temperature:{type:'number',minimum:-273.15}},required:['temperature']},
    readings:{type:'array',items:{type:'array',items:{oneOf:[
      {type:'number',minimum:0},{type:'string',minLength:1},
      {type:'object',properties:{value:{type:'number'},unit:{type:'string',enum:['Pa','MPa']}},required:['value']}
    ]}}}
  },required:['settings','readings']}}
},required:['name','runs']};

let preview = null, schemaToken = 0, schemaTimer, project, activeSheet, grid;
let pending = [], sending = null, failure = null, history = [], redoStack = [], selected;
let retryBatch=null;
let worker, workerId = 0, editVersion = 0, canonicalVersion = 0, workerErrors = new Map();
let errorCells = new Map(), currentErrors = [], complete = false, downloadedJson;
let timings = [], editStarts = new Map();
let exampleSource=null, generatingExamples=false;
let bubbleTarget=null, bubbleAnchor=null, bubbleFrame=0, bubbleLeaveTimer;
let parentEntries=new Map(),sheetSwitch=Promise.resolve(),deletePlan=null,viewVersion=0;
const parentKey=values=>JSON.stringify(values.map((value,index)=>index?Number(value):value));
const fillingOptions=()=>({state:$('preserve-state').checked,inline_scalars:$('inline-scalars').checked});

function notice(message = '') {$('notice').textContent = message; $('notice').hidden = !message;}
async function api(url, options = {}) {
  const res = await fetch(url, {headers:{'Content-Type':'application/json'}, ...options});
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    const error = new Error(typeof body.detail === 'string' ? body.detail : body.errors?.[0]?.message || `Request failed (${res.status})`);
    error.body = body; throw error;
  }
  return res.json();
}
function bind(id, fn) {$(id).addEventListener('click', () => Promise.resolve().then(fn).catch(e => notice(e.message)));}
function letters(index) {let s=''; for(index++; index>0; index=Math.floor((index-1)/26))s=String.fromCharCode(65+(index-1)%26)+s; return s;}
function address(sheet,row,col) {return `${letters(col)}${sheet.firstRow+row}`;}
function textNode(tag,text,cls) {const node=document.createElement(tag);node.textContent=text;if(cls)node.className=cls;return node;}
function download(blob,name) {const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),2000);}

function treeNode(name, schema, required=false) {
  const details=document.createElement('details');details.open=true;
  const summary=document.createElement('summary');summary.append(textNode('strong',name));
  const type=schema===false?'forbidden':schema===true?'any':schema.type || (schema.properties?'object':schema.items||schema.prefixItems?'array':schema.oneOf?'one of':schema.anyOf?'any of':schema.allOf?'all of':'value');
  summary.append(textNode('span',Array.isArray(type)?type.join(' | '):type,'type'));
  if(required)summary.append(textNode('span','required','required'));
  details.append(summary);
  if(!schema || typeof schema!=='object')return details;
  const rules=Object.entries(schema).filter(([k])=>['enum','const','minimum','maximum','exclusiveMinimum','exclusiveMaximum','multipleOf','minLength','maxLength','pattern','format','minItems','maxItems','uniqueItems','minProperties','maxProperties','minContains','maxContains'].includes(k));
  if(rules.length)details.append(textNode('div',rules.map(([k,v])=>`${k}: ${JSON.stringify(v)}`).join('; '),'constraints'));
  if(schema.description)details.append(textNode('div',schema.description,'constraints'));
  const children=document.createElement('div');children.className='children';
  for(const [key,value] of Object.entries(schema.properties||{}))children.append(treeNode(key,value,schema.required?.includes(key)));
  if(schema.items!==undefined)children.append(treeNode('Array item',schema.items));
  for(const key of ['prefixItems','oneOf','anyOf','allOf'])for(const [i,value] of (schema[key]||[]).entries())children.append(treeNode(`${key} ${i+1}`,value));
  for(const key of ['contains','propertyNames'])if(schema[key]!==undefined)children.append(treeNode(key,schema[key]));
  if(children.childNodes.length)details.append(children);
  return details;
}
async function parseSchema() {
  const token=++schemaToken;
  preview=null;$('generate').disabled=true;$('normalized').disabled=true;$('schema-examples').disabled=true;
  if(!$('schema-input').value.trim()){$('parse-status').textContent='';$('schema-tree').replaceChildren();$('sheet-count').textContent='';$('adjustments').hidden=true;return;}
  $('parse-status').textContent='Checking schema…';
  try {
    const schema=JSON.parse($('schema-input').value);
    const response=await api('/api/schema',{method:'POST',body:JSON.stringify({schema,...fillingOptions()})});
    if(token!==schemaToken)return;
    preview=response;
    $('schema-tree').replaceChildren(treeNode(response.schema.title||'Record',response.schema));
    $('sheet-count').textContent=`${response.sheets.length} ${response.sheets.length===1?'worksheet':'worksheets'}`;
    $('parse-status').textContent=response.changes.length?`${response.changes.length} schema adjustments`:'Valid schema';
    $('generate').disabled=false;$('normalized').disabled=false;$('schema-examples').disabled=false;
    $('adjustments').hidden=!response.changes.length;
    $('adjustment-title').textContent=`${response.changes.length} schema adjustments`;
    $('adjustment-list').replaceChildren(...response.changes.map(c=>{const div=document.createElement('div');div.append(textNode('code',c.path),document.createTextNode(` — ${c.action}. ${c.reason}`));return div;}));
    localStorage.setItem('jexcel.schema',$('schema-input').value);
  } catch(e) {
    if(token!==schemaToken)return;
    $('parse-status').textContent=e.message;
    $('sheet-count').textContent='Needs attention';$('adjustments').hidden=true;
    $('schema-tree').replaceChildren();
  }
}
$('schema-input').addEventListener('input',()=>{schemaToken++;preview=null;$('generate').disabled=true;$('normalized').disabled=true;$('schema-examples').disabled=true;clearTimeout(schemaTimer);schemaTimer=setTimeout(parseSchema,180);});
$('preserve-state').addEventListener('change',parseSchema);
$('inline-scalars').addEventListener('change',parseSchema);
bind('example',()=>{$('schema-input').value=JSON.stringify(EXAMPLE,null,2);return parseSchema();});
bind('format-schema',()=>{$('schema-input').value=JSON.stringify(JSON.parse($('schema-input').value),null,2);return parseSchema();});
bind('normalized',()=>download(new Blob([JSON.stringify(preview.schema,null,2)],{type:'application/json'}),'schema.json'));
bind('generate',async()=>{
  await flush();
  if(!preview)return;
  $('generate').disabled=true;
  try {await openProject(await api('/api/projects',{method:'POST',body:JSON.stringify({schema:preview.schema,...fillingOptions()})}));}
  finally {$('generate').disabled=!preview;}
});

function showExampleDialog(schema,options) {
  exampleSource={schema:structuredClone(schema),state:options.state,inline_scalars:options.inline_scalars};
  $('example-error').textContent='';$('example-dialog').showModal();
}
bind('schema-examples',()=>{if(preview)showExampleDialog(preview.schema,fillingOptions());});
bind('workbook-examples',()=>showExampleDialog(project.schema,project.options));
bind('close-examples',()=>{if(!generatingExamples)$('example-dialog').close();});
$('example-dialog').addEventListener('cancel',e=>{if(generatingExamples)e.preventDefault();});
bind('generate-examples',async()=>{
  const count=Number($('example-count').value);
  if(!Number.isInteger(count)||count<1||count>20){$('example-error').textContent='Enter a record count between 1 and 20.';return;}
  generatingExamples=true;$('generate-examples').disabled=true;$('close-examples').disabled=true;
  $('generate-examples').textContent='Generating…';$('example-error').textContent='';
  try {
    await flush();
    const previous=project?.id;
    const result=await api('/api/examples',{method:'POST',body:JSON.stringify({...exampleSource,count,seed:crypto.getRandomValues(new Uint32Array(1))[0]})});
    if(previous)localStorage.setItem('jexcel.previous.'+result.id,previous);
    await openProject(result);$('example-dialog').close();
  }catch(e){$('example-error').textContent=e.message;}
  finally{generatingExamples=false;$('generate-examples').disabled=false;$('close-examples').disabled=false;$('generate-examples').textContent='Generate in new workbook';}
});
bind('previous-workbook',async()=>{
  await flush();const id=localStorage.getItem('jexcel.previous.'+project.id);
  if(id)await openProject(await api('/api/projects/'+id));
});

function switchView(workbook) {
  hideErrorBubble();
  $('schema-view').hidden=workbook;$('workbook-view').hidden=!workbook;
  $('schema-step').classList.toggle('active',!workbook);$('workbook-step').classList.toggle('active',workbook);
  if(workbook&&grid)grid.redraw(true);
}
bind('schema-step',()=>switchView(false));
bind('workbook-step',()=>switchView(true));
async function openProject(value) {
  await sheetSwitch.catch(()=>{});
  project=value;pending=[];failure=null;retryBatch=null;history=[];redoStack=[];editVersion=0;canonicalVersion=0;editStarts.clear();
  localStorage.setItem('jexcel.project',project.id);
  $('workbook-step').disabled=false;$('review-step').disabled=false;
  $('workbook-title').textContent=project.schema.title||'Untitled workbook';
  $('timing').textContent='';
  $('example-info').hidden=!project.isExample;
  $('previous-workbook').hidden=!localStorage.getItem('jexcel.previous.'+project.id);
  $('schema-input').value=JSON.stringify(project.schema,null,2);
  $('preserve-state').checked=project.options.state;
  $('inline-scalars').checked=project.options.inline_scalars;
  parseSchema();
  $('resume-area').hidden=false;notice();
  worker?.terminate();worker=new Worker('/static/worker.mjs',{type:'module'});workerErrors.clear();
  worker.onmessage=({data})=>{
    if(data.error)return; // The canonical server validator remains authoritative.
    for(const change of data.changes||[]){const key=change.sheet+':'+change.row;if(change.issues.length)workerErrors.set(key,change);else workerErrors.delete(key);}
    if(data.id>canonicalVersion&&data.id===editVersion){
      const issues=[];
      const messages={invalid_key:['A record ID and positive whole-number indices are required.','Complete the row key.'],duplicate_key:['This row key is used more than once.','Give each item a distinct index within its parent.'],missing_parent:['No matching parent row exists.','Correct the parent references or add the parent row.'],sequence_gap:['An array position needs an explicit value or state.','Add the position with null, an empty container, or its data.'],scalar_type:['This value does not match the field type.','Use the type shown in the column.'],conflicting_fields:['More than one alternative is filled.','Keep only the intended alternative.']};
      for(const row of workerErrors.values())for(const issue of row.issues){const [message,suggestion]=messages[issue.code]||[issue.code,'Check the highlighted cells.'];issues.push({code:issue.code,message:issue.message||message,suggestion,locations:issue.columns.map(col=>({sheet:row.sheet,cell:letters(col)+row.row}))});}
      renderErrors(issues,false);markTiming(data.id,'local');
    }
  };
  worker.postMessage({id:0,type:'init',fixture:{sheets:project.sheets}});
  switchView(true);await showSheet(project.sheets[0].name);
  renderErrors(project.validation.errors,true);
  $('save-status').textContent='Saved locally';
}

function rowsFor(sheet) {
  const count=Math.max(20,sheet.rows.length+5);
  return Array.from({length:count},(_,r)=>Object.assign({_row:r},Object.fromEntries(sheet.columns.map(c=>['c'+c.index,sheet.rows[r]?.[c.index]??null]))));
}
function parentChoices(sheet, rowIndex, column) {
  if(!sheet.parent)return [];
  const parent=project.sheets.find(s=>s.name===sheet.parent), current=sheet.rows[rowIndex]||[];
  if(column>=parent.keyCount)return [];
  const values=parent.rows.filter(row=>row.slice(0,column).every((v,i)=>String(v)===String(current[i])))
    .map(row=>row[column]).filter(v=>!blank(v));
  return [...new Set(values.map(String))];
}
let parentGrid=null, parentSelection=null;
function usableKey(values,count) {
  const key=values.slice(0,count);
  return key.length===count&&typeof key[0]==='string'&&!blank(key[0])&&key.slice(1).every(v=>!blank(v)&&typeof v!=='boolean'&&Number.isSafeInteger(Number(v))&&Number(v)>0);
}
function parentButton(cell,sheet) {
  const button=textNode('button','Select parent','choose-parent');
  button.type='button';button.setAttribute('aria-label',`Choose parent for row ${sheet.firstRow+cell.getRow().getIndex()}`);
  button.addEventListener('click',event=>{event.stopPropagation();openParentDialog(sheet,cell.getRow().getIndex()).catch(e=>notice(e.message));});
  return button;
}
async function openParentDialog(sheet,row) {
  await flush();hideErrorBubble();
  const parent=project.sheets.find(s=>s.name===sheet.parent);
  parentEntries=new Map();
  for(const values of parent.rows)if(usableKey(values,parent.keyCount)){
    const token=parentKey(values.slice(0,parent.keyCount));parentEntries.set(token,(parentEntries.get(token)||0)+1);
  }
  parentSelection={sheet,row,parent,chosen:null};
  $('parent-dialog-title').textContent=`Choose parent · ${sheetLabel(parent)}`;
  $('parent-dialog-target').textContent=`For ${sheetLabel(sheet)} · row ${sheet.firstRow+row}`;
  $('parent-selection-status').textContent=parentEntries.size?'':'No parent entries';
  $('confirm-parent').disabled=true;
  parentGrid?.destroy();parentGrid=null;
  $('parent-dialog').showModal();
  parentGrid=new Tabulator('#parent-grid',{data:rowsFor(parent),index:'_row',columns:columnsFor(parent,true),height:420,layout:'fitDataFill',columnHeaderVertAlign:'middle',selectableRows:1,
    selectableRowsCheck:component=>{const values=parent.rows[component.getIndex()]||[];return usableKey(values,parent.keyCount)&&parentEntries.get(parentKey(values.slice(0,parent.keyCount)))===1;}});
  await new Promise(resolve=>parentGrid.on('tableBuilt',resolve));
  parentGrid.on('rowClick',(_,component)=>{
    const values=parent.rows[component.getIndex()]||[],key=values.slice(0,parent.keyCount);
    parentGrid.deselectRow();
    if(!usableKey(values,parent.keyCount)){
      parentSelection.chosen=null;$('confirm-parent').disabled=true;
      $('parent-selection-status').textContent=values.every(blank)?'Empty row':`Incomplete or invalid ${parent.keyCount===1?'Data ID':'Data ID or entry number'}.`;
      return;
    }
    if(parentEntries.get(parentKey(key))!==1){
      parentSelection.chosen=null;$('confirm-parent').disabled=true;$('parent-selection-status').textContent='These identifiers occur on more than one parent row. Correct them in the parent sheet first.';return;
    }
    component.select();parentSelection.chosen=key.map((v,i)=>i?Number(v):v);
    $('confirm-parent').disabled=false;$('parent-selection-status').textContent='';
  });
  const current=(sheet.rows[row]||[]).slice(0,parent.keyCount);
  const existing=parent.rows.findIndex(values=>usableKey(values,parent.keyCount)&&parentKey(values.slice(0,parent.keyCount))===parentKey(current));
  if(existing>=0&&parentEntries.get(parentKey(current))===1){
    parentGrid.selectRow(existing);parentSelection.chosen=current.map((v,i)=>i?Number(v):v);$('confirm-parent').disabled=false;
    $('parent-selection-status').textContent='';
    await parentGrid.scrollToRow(existing,'center',true);
  }
}
bind('close-parent',()=>$('parent-dialog').close());
bind('cancel-parent',()=>$('parent-dialog').close());
bind('edit-parent-sheet',async()=>{const name=parentSelection.parent.name;$('parent-dialog').close();await showSheet(name);});
bind('confirm-parent',async()=>{
  const selection=parentSelection;if(!selection?.chosen)return;
  const {sheet,row,chosen}=selection;
  $('confirm-parent').disabled=true;
  try{
    await submit(planParent(project.sheets,sheet,row,chosen),true);$('parent-dialog').close();
    const field=sheet.columns.find(c=>c.index>=sheet.keyCount&&!['state','link'].includes(c.kind))||sheet.columns.find(c=>c.kind==='link');
    await locate({sheet:sheet.name,cell:address(sheet,row,field?.index??0)});
  }catch(error){$('parent-selection-status').textContent=error.message;$('confirm-parent').disabled=false;}

});
function valueEditor(cell,onRendered,success,cancel,params={}) {
  const wrap=document.createElement('div'),input=document.createElement('input');
  input.value=cell.getValue()??'';
  input.style.cssText='width:100%;height:100%;min-width:0;border:0;padding:4px;box-sizing:border-box';
  wrap.style.cssText='display:flex;width:100%;height:100%';wrap.append(input);let done=false;
  for(const name of ['pointerdown','mousedown','mousemove','mouseup','click','dblclick'])wrap.addEventListener(name,event=>event.stopPropagation());
  const commit=()=>{if(!done){done=true;success(input.value);}};
  if(params.values){
    const select=document.createElement('select');select.className='cell-choice';select.tabIndex=-1;select.setAttribute('aria-label','Choose value');
    for(const value of [...new Set(params.values)])select.append(new Option(value===''?'(Clear)':String(value),String(value)));
    select.value=String(input.value);
    select.addEventListener('change',()=>{input.value=select.value;commit();});
    select.addEventListener('blur',event=>{if(!wrap.contains(event.relatedTarget))commit();});
    select.addEventListener('keydown',event=>event.stopPropagation());wrap.append(select);
  }
  input.addEventListener('blur',event=>{if(!wrap.contains(event.relatedTarget))commit();});
  input.addEventListener('keydown',event=>{
    if(event.key!=='Tab')event.stopPropagation();
    if(event.key==='Enter'){event.preventDefault();commit();}
    else if(event.key==='Escape'){event.preventDefault();done=true;cancel();}
  });
  onRendered(()=>{
    hideErrorBubble();input.focus();
    const item=cellIssues(cell,activeSheet).find(issue=>issue.inlineItem)?.inlineItem;
    if(item)input.setSelectionRange(item.start,item.end);else input.select();
  });return wrap;
}
function hasRowValues(cell,sheet) {
  const data=cell.getRow().getData();
  return sheet.columns.some(column=>column.kind!=='link'&&!blank(data['c'+column.index]));
}
function headingTitle(label,hint={}) {
  const required=hint.required?'<span class="header-required" aria-label="Required" title="Required">*</span>':'';
  const rules=(hint.rules||[]).map(rule=>`<span>${esc(rule)}</span>`).join('');
  return `<span class="field-heading" title="${esc(hint.description||'')}"><span class="field-name">${esc(label)}${required}</span>${rules?`<span class="header-rules">${rules}</span>`:''}</span>`;
}
function columnsFor(sheet,readonly=false) {
  const root=[];
  for(const col of sheet.columns) {
    let columns=root;
    col.heading.slice(0,-1).forEach((label,depth)=>{
      const key=JSON.stringify([col.path.slice(0,sheet.path.length+depth+1),col.heading.slice(0,depth+1)]);
      let group=columns.find(c=>c._key===key);
      if(!group){group={title:headingTitle(label,col.heading_hints?.[depth]),_key:key,columns:[],headerHozAlign:'center'};columns.push(group);}
      columns=group.columns;
    });
    const choices=col.choices;
    const isRef=sheet.parent&&col.index<sheet.keyCount-1;
    columns.push({title:esc(col.heading.at(-1)),field:'c'+col.index,width:col.kind==='state'?115:col.kind==='link'?145:col.kind==='index'?115:160,
      headerSort:col.kind!=='link',headerHozAlign:'center',vertAlign:'middle',
      editor:readonly||col.kind==='link'?false:valueEditor,
      editorParams:choices||isRef?cell=>({values:['',...(choices||parentChoices(sheet,cell.getRow().getIndex(),col.index))]}):{},
      formatter:cell=>{
        const element=cell.getElement(), row=cell.getRow().getIndex();
        element.classList.toggle('link-cell',col.kind==='link'&&hasRowValues(cell,sheet));element.classList.toggle('index-cell',col.index<sheet.keyCount);
        decorateCell(cell,sheet);
        return col.kind==='inline'?inlineMarkup(cell,sheet):esc(col.kind==='link'?(hasRowValues(cell,sheet)?'Open entries ↗':''):cell.getValue());
      },
      cellClick:(event,cell)=>{
        if(readonly)return;
        selectCell(sheet,cell.getRow().getIndex(),col.index);
        showErrorBubble(selected);
        if(col.kind==='link'&&hasRowValues(cell,sheet))openEntries(sheet,selected.row,col).catch(e=>notice(e.message));
      },
      cellMouseEnter:(event,cell)=>!readonly&&showErrorBubble({sheet:sheet.name,row:cell.getRow().getIndex(),col:col.index},'hover'),
      cellMouseLeave:()=>{if(readonly)return;bubbleLeaveTimer=setTimeout(()=>showErrorBubble(selected),150);}
    });
  }
  // Private grouping keys must not be passed to the grid library.
  function clean(items){return items.map(({_key,...item})=>item.columns?{...item,columns:clean(item.columns)}:item);}
  const prefix=[{title:'Row',field:'_row',width:60,frozen:!readonly,headerSort:false,hozAlign:'center',formatter:c=>c.getValue()+sheet.firstRow,cellClick:(_,cell)=>{
    if(readonly)return;
    const row=cell.getRow(),first=row.getCell('c0'),last=row.getCell('c'+(sheet.columns.length-1)),range=grid.getRanges()[0];
    if(range)range.setBounds(first,last);else grid.addRange(first,last);
    selectCell(sheet,row.getIndex(),0);first.getElement().focus();
  }}];
  if(sheet.parent&&!readonly)prefix.push({title:'Parent',field:'_parent',width:130,frozen:true,headerSort:false,clipboard:false,formatter:cell=>parentButton(cell,sheet)});
  return [...prefix,...clean(root)];
}
function showSheet(name) {
  viewVersion++;
  sheetSwitch=sheetSwitch.catch(()=>{}).then(()=>buildSheet(name));return sheetSwitch;
}
async function buildSheet(name) {
  hideErrorBubble();
  activeSheet=project.sheets.find(s=>s.name===name);selected=null;
  $('sheet-tabs').replaceChildren(...project.sheets.map(s=>{
    const b=textNode('button',sheetLabel(s));
    b.classList.toggle('active',s===activeSheet);b.role='tab';b.setAttribute('aria-selected',String(s===activeSheet));
    b.onclick=()=>showSheet(s.name).catch(error=>notice(error.message));return b;
  }));
  $('sheet-title').textContent=sheetLabel(activeSheet);
  $('sheet-help').textContent=activeSheet.parent?'':'Data IDs must be unique.';
  grid?.destroy();
  const sheet=activeSheet;
  grid=new Tabulator('#grid',{data:rowsFor(sheet),index:'_row',columns:columnsFor(sheet),height:425,layout:'fitDataFill',
    columnHeaderVertAlign:'middle',selectableRange:1,selectableRangeColumns:false,selectableRangeRows:false,
    editTriggerEvent:'dblclick',clipboard:'copy',clipboardCopyConfig:{columnHeaders:false,columnGroups:false},
    clipboardCopyRowRange:'range',rowFormatter:row=>row.getCells().forEach(c=>decorateCell(c,sheet))});
  await new Promise(resolve=>grid.on('tableBuilt',resolve));
  grid.on('cellEdited',cell=>{
    const col=Number(cell.getField().slice(1)),row=cell.getRow().getIndex();
    if(Number.isNaN(col))return;
    selectCell(sheet,row,col);
    submit([{sheet:sheet.name,row,cells:[[col,cell.getValue()]]}],true).catch(e=>notice(e.message));
  });
  grid.on('rangeChanged',range=>{
    const row=range.getRows()[0],column=range.getColumns()[0],field=column?.getField();
    if(row&&field?.startsWith('c')){
      selectCell(sheet,row.getIndex(),Number(field.slice(1)));
      showErrorBubble(selected);
    }
  });
  $('row-count').textContent=`${sheet.rows.filter(r=>r.some(v=>!blank(v))).length} filled rows`;
  updateControls();
}
function updateControls() {
  $('undo').disabled=!history.length;$('redo').disabled=!redoStack.length;
  const values=selected?.sheet===activeSheet?.name?activeSheet.rows[selected.row]:null;
  $('clear-row').disabled=!values?.some(v=>!blank(v));
  $('clear-row').title=selected?`Delete entry at row ${activeSheet.firstRow+selected.row}`:'Select an entry to delete';
}
function selectCell(sheet,row,col) {
  if(selected?.sheet!==sheet.name||selected?.row!==row||selected?.col!==col)document.querySelectorAll('#grid .focus-cell').forEach(element=>element.classList.remove('focus-cell'));
  selected={sheet:sheet.name,row,col};
  updateControls();
}
function cellIssues(cell,sheet) {
  const col=Number(cell.getField().slice(1));
  return errorCells.get(sheet.name+'!'+address(sheet,cell.getRow().getIndex(),col))||[];
}
function inlineMarkup(cell,sheet) {
  const value=String(cell.getValue()??''),items=cellIssues(cell,sheet).map(issue=>issue.inlineItem).filter(Boolean).sort((a,b)=>a.start-b.start);
  let html='',pos=0;
  for(const item of items){
    if(item.start<pos)continue;
    html+=esc(value.slice(pos,item.start))+`<mark class="invalid-list-item" aria-label="${esc(`List item ${item.index}: ${item.text}`)}">${esc(value.slice(item.start,item.end))||'∅'}</mark>`;
    pos=item.end;
  }
  return `<span class="inline-list">${html+esc(value.slice(pos))}</span>`;
}
function decorateCell(cell,sheet=activeSheet) {
  const field=cell.getField();
  if(field==='_parent'&&sheet===activeSheet){cell.getElement().replaceChildren(parentButton(cell,sheet));return;}
  if(!field.startsWith('c'))return;
  const col=Number(field.slice(1)),key=sheet.name+'!'+address(sheet,cell.getRow().getIndex(),col),issue=errorCells.get(key);
  cell.getElement().classList.toggle('error-cell',!!issue);
  cell.getElement().setAttribute('aria-invalid',String(!!issue));
  cell.getElement().removeAttribute('title');
  if(sheet.columns[col]?.kind==='inline'&&!cell.getElement().classList.contains('tabulator-editing')){
    cell.getElement().innerHTML=inlineMarkup(cell,sheet);
  }
  if(sheet.columns[col]?.kind==='link'){
    const filled=hasRowValues(cell,sheet);
    cell.getElement().classList.toggle('link-cell',filled);
    cell.getElement().textContent=filled?'Open entries ↗':'';
  }
}
function hideErrorBubble() {
  clearTimeout(bubbleLeaveTimer);
  $('cell-error-bubble').hidden=true;
  bubbleAnchor?.removeAttribute('aria-describedby');
  bubbleAnchor=null;bubbleTarget=null;
}
function positionErrorBubble() {
  if(!bubbleTarget||!grid)return;
  const row=grid.getRow(bubbleTarget.row),cell=row&&row.getCell('c'+bubbleTarget.col);
  const element=cell&&cell.getElement(),holder=$('grid').querySelector('.tabulator-tableholder');
  const bubble=$('cell-error-bubble');
  if(!element?.isConnected||!holder){bubble.hidden=true;return;}
  const r=element.getBoundingClientRect(),area=holder.getBoundingClientRect();
  if(r.bottom<=Math.max(0,area.top)||r.top>=Math.min(innerHeight,area.bottom)||
     r.right<=Math.max(0,area.left)||r.left>=Math.min(innerWidth,area.right)){
    bubble.hidden=true;bubbleAnchor?.removeAttribute('aria-describedby');return;
  }
  bubble.hidden=false;
  bubbleAnchor?.removeAttribute('aria-describedby');bubbleAnchor=element;
  element.setAttribute('aria-describedby','cell-error-bubble');
  const size=bubble.getBoundingClientRect(),center=(Math.max(r.left,area.left)+Math.min(r.right,area.right))/2;
  const left=Math.max(8,Math.min(center-30,innerWidth-size.width-8));
  const below=r.bottom+8+size.height<=innerHeight-8;
  const top=below?r.bottom+8:Math.max(8,r.top-size.height-8);
  bubble.style.left=left+'px';bubble.style.top=top+'px';
  bubble.dataset.side=below?'below':'above';
  bubble.style.setProperty('--arrow-x',Math.max(12,Math.min(center-left,size.width-16))+'px');
}
function showErrorBubble(target,mode='selected') {
  clearTimeout(bubbleLeaveTimer);
  if($('grid').querySelector('.tabulator-editing')){hideErrorBubble();return;}
  if(!target||target.sheet!==activeSheet?.name||$('workbook-view').hidden){hideErrorBubble();return;}
  const key=target.sheet+'!'+address(activeSheet,target.row,target.col),issues=errorCells.get(key);
  if(!issues?.length){hideErrorBubble();return;}
  bubbleTarget={...target,mode};
  const bubble=$('cell-error-bubble');
  bubble.replaceChildren(textNode('strong',`${address(activeSheet,target.row,target.col)} · ${columnLabel(activeSheet.columns[target.col])}`,'bubble-address'));
  const content=document.createElement('div');content.className='bubble-content';bubble.append(content);
  for(const issue of issues.slice(0,3)){
    const item=document.createElement('div');item.className='bubble-issue';
    item.append(errorCopy(issue));
    if(issue.parentSelection)item.append(parentRepairButton(issue));
    content.append(item);
  }
  if(issues.length>3)content.append(textNode('p',`${issues.length-3} more issues`));
  positionErrorBubble();
}
function scheduleBubblePosition() {
  if(!bubbleTarget||bubbleFrame)return;
  bubbleFrame=requestAnimationFrame(()=>{bubbleFrame=0;positionErrorBubble();});
}
document.addEventListener('scroll',scheduleBubblePosition,true);
$('cell-error-bubble').addEventListener('mouseenter',()=>clearTimeout(bubbleLeaveTimer));
$('cell-error-bubble').addEventListener('mouseleave',()=>{bubbleLeaveTimer=setTimeout(()=>showErrorBubble(selected),150);});
window.addEventListener('resize',scheduleBubblePosition);
new ResizeObserver(scheduleBubblePosition).observe($('grid'));
document.addEventListener('keydown',e=>{if(e.key==='Escape')hideErrorBubble();});
document.addEventListener('pointerdown',e=>{if(!e.target.closest('#grid, #cell-error-bubble'))hideErrorBubble();});
function renderErrors(errors,full) {
  currentErrors=errors||[];complete=full;errorCells=new Map();
  const {entries,cards}=presentErrors(currentErrors,project.sheets);
  for(const entry of entries)for(const loc of entry.error.locations||[]){
    const key=loc.sheet+'!'+loc.cell;
    if(!errorCells.has(key))errorCells.set(key,[]);
    errorCells.get(key).push(entry);
  }
  const hasErrors=currentErrors.length>0;
  document.querySelector('.validation').classList.toggle('has-errors',hasErrors);
  $('workbook-layout').classList.toggle('with-errors',hasErrors);
  $('error-sidebar').setAttribute('aria-hidden',String(!hasErrors));
  $('error-sidebar').inert=!hasErrors;
  if(grid)for(const row of grid.getRows('visible'))for(const cell of row.getCells())decorateCell(cell);
  const issueCount=cards.reduce((n,entry)=>n+1+entry.related.length,0);
  $('validation-title').textContent=full?issueCount?`${issueCount} ${issueCount===1?'issue':'issues'}`:'No errors found':issueCount?'Checking…':'Checking data…';
  $('errors').replaceChildren();
  showErrorBubble(bubbleTarget||selected);scheduleBubblePosition();
  if(!currentErrors.length)return;
  for(const entry of cards.slice(0,100))$('errors').append(errorCard(entry));
  if(cards.length>100)$('errors').append(textNode('p',`Showing the first 100 problems. The other cells are also highlighted.`,'empty'));
}
function errorCopy(entry) {
  const box=document.createElement('div');box.className='error-copy';
  box.append(textNode('strong',entry.title,'error-headline'));
  if(entry.suggestion)box.append(textNode('p',entry.suggestion,'error-fix'));
  return box;
}
function parentRepairButton(entry) {
  const button=textNode('button','Select parent','error-repair');button.type='button';
  button.onclick=async()=>{
    const {sheet,row}=entry.parentSelection;
    try{if(activeSheet.name!==sheet)await showSheet(sheet);await openParentDialog(project.sheets.find(s=>s.name===sheet),row);}
    catch(error){notice(error.message);}
  };
  return button;
}
function errorCard(entry,nested=false) {
  const div=document.createElement('div');div.className=nested?'related-error':'error-item';
  const description=document.createElement('div');description.className='error-description';
  description.append(textNode('span',entry.scope,'error-sheet'));
  const actions=document.createElement('div');actions.className='error-actions';
  const actionButton=action=>{
    const label=action.location?`${action.sheet===entry.scope?'':action.sheet+' · '}${action.location.cell}`:action.label;
    const button=textNode('button',label,'error-location');
    button.type='button';
    button.setAttribute('aria-label',action.location?`Go to ${action.sheet}, cell ${action.location.cell}`:action.label);
    button.title=action.location?`Show and highlight ${action.sheet} · ${action.location.cell}`:action.label;
    button.onclick=()=>Promise.resolve(action.location?locate(action.location):showSheet(action.sheetName)).catch(e=>notice(e.message));
    return button;
  };
  for(const action of entry.actions.slice(0,4))actions.append(actionButton(action));
  if(entry.actions.length>4){
    const more=document.createElement('details'),summary=textNode('summary',`Show ${entry.actions.length-4} more locations`);more.append(summary);
    for(const action of entry.actions.slice(4))more.append(actionButton(action));
    actions.append(more);
  }
  if(entry.actions.length)description.append(actions);
  description.append(errorCopy(entry));
  if(entry.parentSelection)description.append(parentRepairButton(entry));
  const context=entry.contextFields.filter(field=>!blank(field.value));
  if(context.length||entry.detail){
    const details=document.createElement('details');details.className='error-details';
    details.append(textNode('summary','Details'));
    if(entry.detail)details.append(textNode('p',entry.detail));
    for(const field of context)details.append(textNode('p',`${field.label}: ${field.value}`));
    description.append(details);
  }
  div.append(description);
  if(entry.related.length){
    const related=document.createElement('details');related.className='related-errors';
    const rows=new Set(entry.related.flatMap(e=>e.actions.filter(a=>a.location).map(a=>a.location.sheet+':'+a.location.cell.replace(/^[A-Z]+/,''))));
    related.append(textNode('summary',`${rows.size} linked ${rows.size===1?'row also needs':'rows also need'} checking`));
    for(const child of entry.related)related.append(errorCard(child,true));
    related.addEventListener('toggle',()=>{
      if(!related.open){
        const panel=$('errors'),top=div.getBoundingClientRect().top-panel.getBoundingClientRect().top+panel.scrollTop;
        panel.scrollTop=Math.min(panel.scrollTop,Math.max(0,top));
      }
      scheduleBubblePosition();
    });div.append(related);
  }
  return div;
}
async function locate(loc) {
  const requestedView=viewVersion;
  // Let the horizontal resize finish before selecting a cell in the grid.
  await Promise.all($('error-sidebar').getAnimations().map(animation=>animation.finished.catch(()=>{})));
  await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
  if(requestedView!==viewVersion)return;
  if(activeSheet.name!==loc.sheet)await showSheet(loc.sheet);
  if(activeSheet.name!==loc.sheet)return;
  const targetGrid=grid;
  const match=loc.cell.match(/^([A-Z]+)(\d+)$/);if(!match)return;
  const row=Number(match[2])-activeSheet.firstRow,col=[...match[1]].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1;
  const component=grid.getRow(row);if(!component)return;
  await grid.scrollToRow(row,'center',true);
  if(grid!==targetGrid)return;
  await grid.getColumn('c'+col).scrollTo('center',true);
  if(grid!==targetGrid)return;
  document.querySelectorAll('.focus-cell').forEach(el=>el.classList.remove('focus-cell'));
  const cell=component.getCell('c'+col),range=grid.getRanges()[0];
  if(range)range.setBounds(cell,cell);else grid.addRange(cell,cell);
  selectCell(activeSheet,row,col);cell.getElement().classList.add('focus-cell');cell.getElement().focus();
  cell.getElement().scrollIntoView({block:'nearest',inline:'nearest'});
  showErrorBubble(selected);
}
async function openEntries(parent,row,col) {
  const key=(parent.rows[row]||[]).slice(0,parent.keyCount);
  if(!usableKey(key,parent.keyCount)){notice('Fill the Data ID and entry numbers first.');return;}
  const target=project.sheets.find(s=>s.name===col.target);
  const matches=target.rows.map((values,index)=>({values,index})).filter(({values})=>usableKey(values,target.keyCount)&&parentKey(values.slice(0,key.length))===parentKey(key));
  matches.sort((a,b)=>Number(a.values[target.keyCount-1])-Number(b.values[target.keyCount-1]));
  let index=matches[0]?.index;
  if(index===undefined){index=target.rows.findIndex(values=>values.every(blank));if(index<0)index=target.rows.length;}
  await showSheet(target.name);
  const field=target.columns.find(c=>c.index>=target.keyCount&&!['state','link'].includes(c.kind));
  await locate({sheet:target.name,cell:address(target,index,field?.index??0)});
}

function markTiming(version,source) {
  const start=editStarts.get(version);if(start===undefined)return;
  requestAnimationFrame(()=>requestAnimationFrame(()=>{
    const ms=performance.now()-start;timings.push({version,source,ms});
    if(version===editVersion)$('timing').textContent=`${Math.round(ms)} ms ${source==='local'?'structural':'complete'} feedback`;
    if(source==='complete')editStarts.delete(version);
  }));
}
async function submit(patches,remember=false) {
  if(!project)return;
  const merged=new Map();
  for(const patch of patches){const key=patch.sheet+':'+patch.row;if(!merged.has(key))merged.set(key,{sheet:patch.sheet,row:patch.row,cells:new Map()});for(const [col,value] of patch.cells)merged.get(key).cells.set(col,value);}
  patches=[...merged.values()].map(p=>({...p,cells:[...p.cells].filter(([col,value])=>{const before=project.sheets.find(s=>s.name===p.sheet).rows[p.row]?.[col];return !Object.is(before,value)&&!(blank(before)&&blank(value));})})).filter(p=>p.cells.length);
  if(!patches.length){updateControls();return;}
  const undo=[];
  for(const patch of patches){
    const sheet=project.sheets.find(s=>s.name===patch.sheet);
    while(sheet.rows.length<=patch.row)sheet.rows.push(Array(sheet.columns.length).fill(null));
    undo.push({sheet:patch.sheet,row:patch.row,cells:patch.cells.map(([c])=>[c,sheet.rows[patch.row][c]??null])});
    for(const [c,v] of patch.cells)sheet.rows[patch.row][c]=v;
  }
  if(remember){
    const first=patches[0],focus=selected&&patches.some(p=>p.sheet===selected.sheet&&p.row===selected.row)?{...selected}:{sheet:first.sheet,row:first.row,col:first.cells[0][0]};
    history.push({undo,redo:structuredClone(patches),focus});redoStack=[];
  }
  const version=++editVersion;editStarts.set(version,performance.now());
  pending.push(...patches);complete=false;
  worker.postMessage({id:version,type:'edit',patches});
  $('save-status').textContent='Saving & checking…';
  if(grid){
    const updates=patches.filter(p=>p.sheet===activeSheet.name).map(p=>Object.assign({_row:p.row},Object.fromEntries(p.cells.map(([c,v])=>['c'+c,v]))));
    if(updates.length)await grid.updateOrAddData(updates);
    $('row-count').textContent=`${activeSheet.rows.filter(r=>r.some(v=>!blank(v))).length} filled rows`;
  }
  updateControls();
  return pump();
}
function pump() {
  if(sending)return sending;
  if(failure)return Promise.reject(failure);
  sending=(async()=>{
    while(retryBatch||pending.length){
      const request=retryBatch||{patches:pending.splice(0),version:editVersion,revision:project.revision,transaction:crypto.randomUUID()};
      const {patches:batch,version,revision,transaction}=request;
      try {
        const result=await api(`/api/projects/${project.id}/cells`,{method:'PATCH',body:JSON.stringify({revision,transaction,patches:batch})});
        retryBatch=null;
        project.revision=result.revision;
        if(version===editVersion){canonicalVersion=version;project.validation=result;renderErrors(result.errors,true);markTiming(version,'complete');}
      }catch(e){retryBatch=request;failure=e;$('retry').hidden=false;$('save-status').textContent='Not saved — retry';notice(e.message);throw e;}
    }
    $('save-status').textContent='Saved locally';
  })().finally(()=>{sending=null;});
  return sending;
}
async function flush(){if(sending)await sending;if(failure)throw failure;if(retryBatch||pending.length)await pump();}
bind('retry',()=>{failure=null;$('retry').hidden=true;notice();return pump();});
async function restoreEdit(item,patches) {
  await submit(patches);
  const target=item.focus,sheet=project.sheets.find(s=>s.name===target.sheet);
  await locate({sheet:sheet.name,cell:address(sheet,target.row,target.col)});
}
bind('undo',async()=>{const item=history.pop();if(item){redoStack.push(item);await restoreEdit(item,item.undo);}});
bind('redo',async()=>{const item=redoStack.pop();if(item){history.push(item);await restoreEdit(item,item.redo);}});
bind('clear-row',()=>{
  if(!selected||selected.sheet!==activeSheet.name)return;
  const patches=planDelete(project.sheets,activeSheet,selected.row);
  const removed=patches.filter(p=>p.cells.length===project.sheets.find(s=>s.name===p.sheet).columns.length&&p.cells.every(([,value])=>value===null));
  deletePlan=patches;$('delete-entry-title').textContent=`Delete entry · row ${activeSheet.firstRow+selected.row}`;
  $('delete-entry-description').textContent=`${sheetLabel(activeSheet)}. This deletes the selected entry${removed.length>1?` and ${removed.length-1} linked ${removed.length===2?'entry':'entries'}`:''}. Remaining entries keep their order and are renumbered when needed. You can undo this deletion.`;
  $('delete-entry-dialog').showModal();
});
bind('cancel-delete',()=>$('delete-entry-dialog').close());
bind('confirm-delete',async()=>{if(!deletePlan)return;await submit(deletePlan,true);$('delete-entry-dialog').close();deletePlan=null;});
bind('add-rows',async()=>{
  const sheet=activeSheet;let row=sheet.rows.findIndex(values=>values.every(blank));if(row<0)row=sheet.rows.length;
  if(!grid.getRow(row))await grid.addData([{_row:row}]);
  await locate({sheet:sheet.name,cell:address(sheet,row,0)});
  if(sheet.parent)await openParentDialog(sheet,row);else grid.getRow(row).getCell('c0').edit();
});
bind('validate',async()=>{await flush();const result=await api(`/api/projects/${project.id}/validate`,{method:'POST'});project.validation=result;renderErrors(result.errors,true);});

// Parse spreadsheet clipboard text, including quoted tabs, quotes and line breaks.
function parseTSV(text) {
  const rows=[];let row=[],value='',quoted=false;
  for(let i=0;i<text.length;i++){
    const c=text[i];
    if(c==='"'&&(quoted||value==='')){if(quoted&&text[i+1]==='"'){value+='"';i++;}else quoted=!quoted;}
    else if(c==='\t'&&!quoted){row.push(value);value='';}
    else if((c==='\n'||c==='\r')&&!quoted){if(c==='\r'&&text[i+1]==='\n')i++;row.push(value);rows.push(row);row=[];value='';}
    else value+=c;
  }
  if(value!==''||row.length) {row.push(value);rows.push(row);}
  return rows;
}
$('grid').addEventListener('paste',event=>{
  if(!selected)return;
  const text=event.clipboardData.getData('text/plain');
  if(!text.includes('\t')&&!text.includes('\n')&&event.target.matches('input,textarea'))return;
  event.preventDefault();event.stopPropagation();
  const patches=parseTSV(text).map((values,r)=>({sheet:activeSheet.name,row:selected.row+r,cells:values.map((v,c)=>[selected.col+c,v]).filter(([c])=>c<activeSheet.columns.length&&activeSheet.columns[c].kind!=='link')}));
  submit(patches,true).catch(e=>notice(e.message));
},true);
$('grid').addEventListener('keydown',event=>{
  if((event.ctrlKey||event.metaKey)&&!event.target.closest('input,textarea,select,button,[contenteditable="true"]')&&!$('grid').querySelector('.tabulator-editing')&&['z','y'].includes(event.key.toLowerCase())){
    event.preventDefault();event.stopImmediatePropagation();
    const button=$(event.key.toLowerCase()==='y'||event.shiftKey?'redo':'undo');if(!button.disabled)button.click();return;
  }
  if(!['Delete','Backspace'].includes(event.key)||event.target.closest('input,textarea,select,button,[contenteditable="true"]')||$('grid').querySelector('.tabulator-editing'))return;
  if(!grid||!activeSheet)return;
  event.preventDefault();event.stopImmediatePropagation();
  const cells=new Map();
  for(const range of grid.getRanges())for(const row of range.getRows())for(const column of range.getColumns()){
    const field=column.getField();if(!/^c\d+$/.test(field))continue;
    const col=Number(field.slice(1));if(activeSheet.columns[col].kind==='link')continue;
    if(blank(activeSheet.rows[row.getIndex()]?.[col]))continue;
    if(!cells.has(row.getIndex()))cells.set(row.getIndex(),new Map());
    cells.get(row.getIndex()).set(col,null);
  }
  const patches=[...cells].map(([row,values])=>({sheet:activeSheet.name,row,cells:[...values]}));
  if(patches.length)submit(patches,true).catch(error=>notice(error.message));
},true);

async function excelDownload(blank=false) {await flush();const res=await fetch(`/api/projects/${project.id}/excel?blank=${blank}`);if(!res.ok)throw new Error('Excel download failed.');download(await res.blob(),blank?'blank-template.xlsx':project.isExample?'example-data.xlsx':'filled-workbook.xlsx');}
bind('template-download',()=>excelDownload(true));bind('workbook-download',()=>excelDownload());
bind('upload-button',()=>{$('upload').click();});
$('upload').addEventListener('change',async()=>{
  const file=$('upload').files[0];if(!file)return;
  try {await flush();const res=await fetch(`/api/projects/${project.id}/excel?revision=${project.revision}`,{method:'POST',body:file});const body=await res.json();if(!res.ok)throw new Error(body.detail||body.errors?.[0]?.message||'Import failed.');await openProject(body);}
  catch(e){notice(e.message);}finally{$('upload').value='';}
});
async function review() {
  await flush();notice();
  const result=await api(`/api/projects/${project.id}/validate`,{method:'POST'});project.validation=result;renderErrors(result.errors,true);
  if(!result.valid){if(result.errors[0]?.locations?.[0])await locate(result.errors[0].locations[0]);return;}
  if(!result.recordCount)throw new Error('Fill at least one record before exporting.');
  $('json-shape').value=result.recordCount===1?'single':'records';
  $('review-summary').textContent=`${result.recordCount} record${result.recordCount===1?'':'s'}`;
  await refreshPreview();$('review-dialog').showModal();
}
async function refreshPreview(){
  $('confirm-export').disabled=true;
  try{const res=await fetch(`/api/projects/${project.id}/json?revision=${project.revision}&shape=${$('json-shape').value}`);
    if(!res.ok){const body=await res.json();throw new Error(body.detail||body.errors?.[0]?.message||'Export failed.');}
    downloadedJson=await res.text();$('json-preview').textContent=downloadedJson.length>150000?downloadedJson.slice(0,150000)+'\n… Preview truncated. The download contains the complete JSON.':downloadedJson;
    $('confirm-export').disabled=false;
  }catch(e){$('json-preview').textContent=e.message;}
}
bind('review',review);bind('review-step',review);bind('close-review',()=>{$('review-dialog').close();});
$('json-shape').addEventListener('change',refreshPreview);
bind('confirm-export',async()=>{await refreshPreview();if($('confirm-export').disabled)return;download(new Blob([downloadedJson],{type:'application/json'}),'records.json');$('review-dialog').close();});
bind('resume',async()=>openProject(await api('/api/projects/'+localStorage.getItem('jexcel.project'))));
window.addEventListener('beforeunload',event=>{if(retryBatch||pending.length||sending){event.preventDefault();event.returnValue='';}});
$('schema-input').value=localStorage.getItem('jexcel.schema')||'';
$('resume-area').hidden=!localStorage.getItem('jexcel.project');
parseSchema();

// Read-only diagnostics plus edit hooks used by the browser integration benchmark.
window.jexcel={get project(){return project;},get grid(){return grid;},get errors(){return currentErrors;},get timings(){return timings;},get complete(){return complete;},submit,flush,showSheet,openProject,parseTSV};
