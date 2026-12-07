// Same delimiter and quoting rules as jexcel.codec.decode_list.
const numberText=/^-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?$/;
function scalar(value,kind) {
  if(kind==='string'){
    if(typeof value!=='string')throw new Error('Enter text in this field. Numeric and Boolean cells have different types.');
    return value;
  }
  if(kind==='boolean'){
    if(typeof value==='boolean')return value;
    if(typeof value==='string'&&['true','false'].includes(value.toLowerCase()))return value.toLowerCase()==='true';
    throw new Error('Enter TRUE or FALSE.');
  }
  if(typeof value==='boolean')throw new Error('Enter a number, not TRUE or FALSE.');
  if(typeof value==='string'){
    if(!numberText.test(value.trim()))throw new Error('Enter a number without a unit or other text.');
    value=Number(value.trim());
  }
  if(typeof value!=='number'||!Number.isFinite(value))throw new Error('Enter a finite number.');
  return value;
}
export function listTokens(value,separator='@') {
  value=String(value);
  const tokens=[];let pos=0;
  while(true){
    const start=pos,quoted=value[pos]==='"';let text='';
    if(quoted){
      pos++;
      while(true){
        if(pos>=value.length)throw new Error('Close the quoted list item.');
        const char=value[pos++];
        if(char==='"'){
          if(value[pos]==='"'){text+='"';pos++;}else break;
        }else text+=char;
      }
      if(pos<value.length&&value[pos]!==separator)throw new Error('Place a separator after the quoted list item.');
    }else{
      let end=value.indexOf(separator,pos);if(end<0)end=value.length;
      text=value.slice(pos,end);pos=end;
      if(/["\r\n]/.test(text))throw new Error('Quote list items containing quotes or line breaks.');
    }
    tokens.push({text,quoted,start,end:pos});
    if(pos===value.length)break;
    pos++;
  }
  return tokens;
}
export function decodeList(value,kind,separator='@') {
  if(typeof value!=='string')return [scalar(value,kind)];
  return listTokens(value,separator).map(({text,quoted},i)=>{
    try{return !quoted&&(text===''||text==='null')?null:scalar(text,kind);}
    catch(error){throw new Error(`List item ${i+1}: ${error.message}`);}
  });
}
