import {IncrementalValidator} from './validator.mjs';
let validator;
self.onmessage=({data})=>{
  try{
    if(data.type==='init'){
      const start=performance.now();validator=new IncrementalValidator(data.fixture);
      const changes=[];
      for(const sheet of validator.sheets.values())sheet.rows.forEach((row,i)=>{
        const issues=validator.errors.get(validator.id(sheet,i));
        if(issues)changes.push({sheet:sheet.name,row:sheet.firstRow+i,issues});
      });
      self.postMessage({id:data.id,engineMs:performance.now()-start,errorRows:validator.errors.size,changes});
    }else{
      self.postMessage({id:data.id,...validator.apply(data.patches)});
    }
  }catch(error){self.postMessage({id:data.id,error:String(error.stack||error)});}
};
