/* Present validation results in the vocabulary of the visible worksheets.
 * This layer does not change validation or edit any cell values.
 */
import {listTokens} from './scalar-list.mjs';
const blank=v=>v===null||v===undefined||v==='';
const quoted=v=>`“${String(v??'')}”`;
export function sheetLabel(sheet) {
  if(!sheet?.path?.length)return 'Records';
  const names=sheet.path.filter(p=>p!==null).map(String);
  let levels=0;
  for(let i=sheet.path.length-1;i>=0&&sheet.path[i]===null;i--)levels++;
  return (names.join(' / ')||'Items')+(levels>1?` (level ${levels})`:'');
}
export function coordinates(cell) {
  const match=cell?.match(/^([A-Z]+)(\d+)$/);
  if(!match)return null;
  return {row:Number(match[2]),col:[...match[1]].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1};
}
export function columnLabel(column) {
  return column?.heading?.join(' / ')||'Value';
}
const normalize=(v,i)=>i===0?v:!blank(v)&&Number.isFinite(Number(v))?Number(v):v;
const token=values=>JSON.stringify(values.map(normalize));
const letter=index=>{let result='';for(index++;index>0;index=Math.floor((index-1)/26))result=String.fromCharCode(65+(index-1)%26)+result;return result;};
const issueLabels={duplicate_key:'Duplicate number',missing_parent:'Missing linked entry',sequence_gap:'Missing number',sequence:'Invalid number',invalid_key:'Invalid identifier',record_id:'Invalid Data ID',conflicting_fields:'Conflicting values',conflicting_structure:'Conflicting entries',schema_oneOf:'Invalid alternative',empty_entry:'Empty entry',schema_required:'Required value',cell_value:'Invalid value',scalar_type:'Invalid type',schema_type:'Invalid type',schema_enum:'Value not allowed',schema_const:'Value not allowed'};

export function presentErrors(errors,sheets) {
  const byName=new Map(sheets.map(s=>[s.name,s])), groups=new Map();
  function groupRows(sheet,row) {
    if(!groups.has(sheet.name)){
      const map=new Map();
      sheet.rows.forEach((values,index)=>{
        if(values.every(blank))return;
        const key=token(values.slice(0,sheet.keyCount-1));
        if(!map.has(key))map.set(key,[]);
        map.get(key).push({values,index});
      });
      groups.set(sheet.name,map);
    }
    return groups.get(sheet.name).get(token(row.slice(0,sheet.keyCount-1)))||[];
  }
  let entries=errors.map(error=>{
    const loc=error.locations?.[0],sheet=byName.get(loc?.sheet),pos=coordinates(loc?.cell);
    const row=sheet?.rows[pos?.row-sheet.firstRow]||[],column=sheet?.columns[pos?.col];
    const field=columnLabel(column),value=row[pos?.col];
    const rowLocations=new Map();
    for(const location of error.locations||[]){
      const p=coordinates(location.cell);if(!p)continue;
      const id=location.sheet+':'+(error.code==='missing_parent'?p.row:location.cell),old=rowLocations.get(id);
      // For a reference error, jump to the most specific index, not its Data ID cell.
      if(!old||error.code==='missing_parent'&&p.col>coordinates(old.cell).col)rowLocations.set(id,location);
    }
    const actions=[...rowLocations.values()].map(location=>({
      label:`Row ${coordinates(location.cell).row} · ${location.cell}`,location,
      sheet:sheetLabel(byName.get(location.sheet)),
    }));
    const context=sheet?row.slice(0,Math.max(1,sheet.keyCount-1)).map((v,i)=>
      `${columnLabel(sheet.columns[i])}: ${String(v??'')}`).join(' · '):'';
    const entry={error,sheet,title:'Check this value.',detail:'',suggestion:'Check the highlighted cell.',
      context,actions,related:[],scope:sheetLabel(sheet),location:loc,
      category:issueLabels[error.code]||'Invalid value',field,
      contextFields:sheet?row.slice(0,Math.max(1,sheet.keyCount-1)).map((v,i)=>({label:columnLabel(sheet.columns[i]),value:String(v??'')})):[]};
    if(error.code==='duplicate_key'){
      const keyCol=sheet.keyCount-1;
      const matching=groupRows(sheet,row).filter(r=>token(r.values.slice(0,sheet.keyCount))===token(row.slice(0,sheet.keyCount)));
      const rows=matching.map(r=>sheet.firstRow+r.index);
      entry.actions=rows.map(r=>({label:`Row ${r} · ${letter(keyCol)}${r}`,location:{sheet:sheet.name,cell:letter(keyCol)+r},sheet:sheetLabel(sheet)}));
      entry.identity=sheet.name+':'+token(row.slice(0,sheet.keyCount));
      const label=columnLabel(sheet.columns[keyCol]),repeated=row[keyCol];
      entry.field=label;entry.value=repeated;
      if(!sheet.parent)entry.category='Duplicate Data ID';
      entry.title=`Rows ${rows.join(', ')} ${rows.length===2?'both':'all'} use ${quoted(repeated)} in ${quoted(label)}.`;
      if(sheet.parent){
        const numbers=groupRows(sheet,row).map(r=>Number(r.values[keyCol])).filter(n=>Number.isSafeInteger(n)&&n>0).sort((a,b)=>a-b);
        const distinct=[...new Set(numbers)];let missing=1;for(const n of distinct){if(n!==missing)break;missing++;}
        entry.suggestion=missing<(distinct.at(-1)||0)?
          `Number ${missing} is missing. Check which row should use ${missing}, or remove a row if it was copied by mistake.`:
          'Give each entry in this group a different number, or remove a row if it was copied by mistake.';
        entry.group=sheet.name+':'+token(row.slice(0,keyCol));
      }else entry.suggestion='Use a different Data ID value for each record, or remove an accidentally copied row.';
    }else if(error.code==='missing_parent'){
      const parent=byName.get(sheet?.parent);
      if(parent){
        const keyCol=parent.keyCount-1,label=columnLabel(parent.columns[keyCol]),wanted=row[keyCol];
        entry.field=label;entry.value=wanted;
        entry.title=`${quoted(label)} ${quoted(wanted)} is missing from ${quoted(sheetLabel(parent))}.`;
        entry.detail=`This ${actions.length>1?'set of rows refers':'row refers'} to that entry, but it is not listed there.`;
        entry.suggestion=`Check the number in ${quoted(sheetLabel(parent))}. Correct ${quoted(label)} here, or add the missing entry there.`;
        entry.parentName=parent.name;
        // Same numbering group, not a claim that one error caused the other.
        if(parent.parent)entry.group=parent.name+':'+token(row.slice(0,parent.keyCount-1));
        entry.actions.push({label:`Open ${sheetLabel(parent)}`,sheet:sheetLabel(parent),sheetName:parent.name});
      }
    }else if(error.code==='sequence_gap'){
      const numbers=groupRows(sheet,row).map(r=>Number(r.values[sheet.keyCount-1])).filter(n=>Number.isSafeInteger(n)&&n>0).sort((a,b)=>a-b);
      let missing=1;for(const n of [...new Set(numbers)]){if(n!==missing)break;missing++;}
      entry.title=`Number ${missing} is missing from ${quoted(columnLabel(sheet.columns[sheet.keyCount-1]))}.`;
      entry.detail=`This group contains ${numbers.slice(0,12).join(', ')}${numbers.length>12?', …':''}.`;
      entry.suggestion='Add this position with its value, or use State to specify null or an empty container.';
    }else if(['sequence','invalid_key'].includes(error.code)){
      const badCol=error.code==='invalid_key'&&typeof row[0]==='string'&&!blank(row[0])?
        row.slice(0,sheet.keyCount).findIndex((v,i)=>i>0&&(blank(v)||typeof v==='boolean'||!Number.isInteger(Number(v))||Number(v)<1)):pos?.col;
      const badValue=row[badCol],badField=columnLabel(sheet?.columns[badCol]);
      entry.field=badField;
      entry.title=`Check ${quoted(badField)}${blank(badValue)?': it is empty.':`: ${quoted(badValue)} is not a valid entry number.`}`;
      entry.suggestion='Enter a whole number starting at 1: 1, 2, 3, …';
      if(badCol===0){entry.title='This row needs a Data ID value.';entry.suggestion='Enter the Data ID value used for this data on the Records sheet.';}
      if(blank(badValue)&&badCol>=0)entry.missingKey={row:pos.row-sheet.firstRow,col:badCol};
    }else if(error.code==='record_id'){
      entry.title='This row needs a text value in Data ID.';entry.suggestion='Enter the Data ID value used on the Records sheet.';
      if(blank(row[0]))entry.missingKey={row:pos.row-sheet.firstRow,col:0};
    }else if(['conflicting_fields','conflicting_structure','schema_oneOf'].includes(error.code)){
      entry.title='More than one type of value is filled for the same entry.';
      const labels=[...new Set((error.locations||[]).map(l=>columnLabel(byName.get(l.sheet)?.columns[coordinates(l.cell)?.col])))];
      entry.detail=`Check ${labels.map(quoted).join(' and ')}.`;
      entry.suggestion='Keep the intended value and clear the other filled alternative.';
      if(error.code==='schema_oneOf'){entry.title='This entry does not match exactly one allowed structure.';entry.suggestion='Check the filled alternative and complete its required fields.';}
    }else if(error.code==='empty_entry'){
      entry.title='This row has a Data ID value and numbers, but no data.';
      entry.suggestion='Fill a value, open its entries sheet to add data, or clear this unused row.';
    }else if(error.code==='schema_required'){
      entry.title=`${quoted(field)} is required.`;entry.suggestion='Fill this field for the current entry.';
    }else if(column?.kind==='inline'&&(error.code==='cell_value'||error.code.startsWith('schema_'))){
      entry.title=error.message;
      entry.suggestion=error.code==='cell_value'?`Separate ${column.itemKind} values with ${column.separator}.`:error.suggestion;
      const ordinal=/^List item (\d+):/.exec(error.message);
      const path=error.path?.split('/').slice(1),itemPath=path?.[column.path.length];
      const index=ordinal?Number(ordinal[1])-1:error.code.startsWith('schema_')&&/^\d+$/.test(itemPath)?Number(itemPath):null;
      if(index!==null){
        try{
          const item=listTokens(value,column.separator)[index];
          if(item){
            entry.inlineItem={...item,index:index+1};
            entry.title=`List item ${index+1}: ${item.text===''?'(empty)':quoted(item.text)}`;
            entry.suggestion=error.code==='cell_value'?error.message.replace(/^List item \d+:\s*/,''):error.suggestion;
          }
        }catch{} // A malformed quoted list still receives a cell-level message.
      }
    }else if(['cell_value','scalar_type','schema_type'].includes(error.code)){
      entry.title=`${quoted(value)} is not valid for ${quoted(field)}.`;
      const type={number:'a number without a unit',string:'text',boolean:'true or false',state:'one of the listed empty-value options'}[column?.kind];
      entry.suggestion=type?`Enter ${type}.`:'Use the value type shown in the column heading.';
    }else if(error.code==='schema_enum'||error.code==='schema_const'){
      entry.title=`Choose an allowed value for ${quoted(field)}.`;
      entry.suggestion=column?.choices?`Allowed values: ${column.choices.map(quoted).join(', ')}.`:'Check the allowed values for this field in the schema.';
    }else if(error.code==='schema_null'){
      entry.title='An unwritten position becomes null.';
      entry.detail=error.message;entry.suggestion=error.suggestion;
    }else if(error.code.startsWith('schema_')){
      entry.title=`Check ${quoted(field)}.`;entry.detail=error.message;entry.suggestion=error.suggestion;
    }else{
      entry.title=error.message;entry.suggestion=error.suggestion;
    }
    return entry;
  });
  // Missing identifiers on one child row share one repair: selecting its parent.
  // Keep every original location for highlighting and navigation.
  const missing=new Map(),merged=[];
  for(const entry of entries){
    if(!entry.missingKey||!entry.sheet?.parent){merged.push(entry);continue;}
    const key=entry.sheet.name+':'+entry.missingKey.row;
    if(!missing.has(key)){missing.set(key,[]);merged.push(missing.get(key));}
    missing.get(key).push(entry);
  }
  entries=merged.map(group=>{
    if(!Array.isArray(group))return group;
    const first=group[0],parent=byName.get(first.sheet.parent);
    const locations=[...new Map(group.flatMap(e=>e.error.locations||[]).map(l=>[l.sheet+'!'+l.cell,l])).values()];
    const needsParent=group.some(e=>e.missingKey.col<parent.keyCount);
    return {...first,error:{...first.error,locations},
      actions:locations.map(location=>({location,sheet:first.scope})),
      field:[...new Set(group.map(e=>e.field))].join(', '),
      title:needsParent?'Parent not selected':`${quoted(first.field)} is empty.`,
      detail:'',suggestion:needsParent?'':first.suggestion,
      parentSelection:needsParent?{sheet:first.sheet.name,row:first.missingKey.row}:null};
  });
  const duplicates=new Map();
  for(const entry of entries)if(entry.error.code==='duplicate_key'&&entry.group&&!duplicates.has(entry.group))duplicates.set(entry.group,entry);
  const cards=[],seen=new Set();
  for(const entry of entries){
    if(entry.identity){if(seen.has(entry.identity))continue;seen.add(entry.identity);}
    const related=entry.error.code==='missing_parent'&&entry.group&&duplicates.get(entry.group);
    if(related)related.related.push(entry);else cards.push(entry);
  }
  return {entries,cards};
}
