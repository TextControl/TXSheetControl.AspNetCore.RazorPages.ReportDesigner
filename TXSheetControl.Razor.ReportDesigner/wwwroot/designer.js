const status=document.getElementById('status');const buttons=[...document.querySelectorAll('button')];
async function run(action){buttons.forEach(b=>b.disabled=true);try{const editor=TXTextControl.TXSheetControl.getControl('designer');await editor.ready;await action(editor);}catch(error){status.textContent=error.message;}finally{buttons.forEach(b=>b.disabled=false);}}
let StreamType;
async function load(editor){const response=await fetch('?handler=Template',{cache:'no-store'});if(!response.ok)throw new Error('Template could not be loaded.');await editor.load(await response.arrayBuffer(),StreamType.InternalWorkbookFormat);status.textContent='Template loaded. Edit the layout, configure its fields, then save.';}
document.addEventListener('txsheetcontrolready',event=>{if(event.target.id==='designer'){StreamType=TXTextControl.TXSheetControl.StreamType;void run(load);}});
document.getElementById('bindings').onclick=()=>run(async editor=>{
 const sheet=editor.workbook.sheets.at(0);
 editor.workbook.setMailMerge({version:1,bindings:[{sheetId:sheet.id,cell:'A5',path:'period',type:'string'},{sheetId:sheet.id,cell:'C5',path:'customer.name',type:'string'}],repeatBlocks:[{id:'services',sheetId:sheet.id,source:'items',templateRange:'A8:D8',fields:[{cell:'A8',path:'description',type:'string'},{cell:'B8',path:'quantity',type:'number'},{cell:'C8',path:'unitPrice',type:'number'}]}]});
 status.textContent='Fields configured: period, customer.name and items[]. Repeating block: A8:D8.';
});
async function post(handler,bytes){const response=await fetch('?handler='+handler,{method:'POST',headers:{'Content-Type':'application/octet-stream','X-CSRF-TOKEN':document.querySelector('input[name="__RequestVerificationToken"]').value},body:bytes});if(!response.ok)throw new Error(await response.text());return response;}
document.getElementById('save').onclick=()=>run(async editor=>{await post('Save',await editor.save(StreamType.InternalWorkbookFormat));status.textContent='Template saved with its layout, formulas and merge definitions.';});
document.getElementById('reload').onclick=()=>run(load);
document.getElementById('preview').onclick=()=>run(async editor=>{const response=await post('Preview',await editor.save(StreamType.InternalWorkbookFormat));const bytes=await response.arrayBuffer();const url=URL.createObjectURL(new Blob([bytes],{type:'application/pdf'}));Object.assign(document.createElement('a'),{href:url,download:'designed-sales-report.pdf'}).click();setTimeout(()=>URL.revokeObjectURL(url),10000);status.textContent='JSON merged into a separate report · PDF preview generated · Total $1,300.';});
