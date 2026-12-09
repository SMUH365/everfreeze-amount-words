/* Ever Freeze Office Add-in shared runtime. */
let pendingDestination=null;
function setStatus(message,kind){const el=document.getElementById("status");if(!el)return;el.textContent=message;el.className=kind||"";}
async function captureDestination(){
  try{
    await Excel.run(async(context)=>{
      const selected=context.workbook.getSelectedRange();
      const dest=selected.getCell(0,0);
      const ws=context.workbook.worksheets.getActiveWorksheet();
      dest.load("address");ws.load("name");await context.sync();
      const full=dest.address;const sep=full.lastIndexOf("!");
      pendingDestination={sheetName:ws.name,address:sep>=0?full.slice(sep+1):full};
    });
    setStatus("Destination saved: "+pendingDestination.sheetName+"!"+pendingDestination.address+". Now select the numeric amount cell in the worksheet.","ok");
  }catch(e){setStatus("Could not capture destination: "+(e&&e.message?e.message:e),"error");}
}
async function startAmountWordsShortcut(){
  await captureDestination();
  try{await Office.addin.showAsTaskpane();}
  catch(e){setStatus("Could not open task pane: "+(e&&e.message?e.message:e),"error");}
}
async function insertAmountWordsFormula(){
  if(!pendingDestination){setStatus("First select a blank destination cell and click “Use selected cell as destination”.","error");return;}
  const button=document.getElementById("insertFormula");if(button)button.disabled=true;
  try{
    let formula="",targetLabel="";
    await Excel.run(async(context)=>{
      const source=context.workbook.getSelectedRange();
      const sourceWs=context.workbook.worksheets.getActiveWorksheet();
      const targetWs=context.workbook.worksheets.getItem(pendingDestination.sheetName);
      const target=targetWs.getRange(pendingDestination.address);
      source.load(["address","values","rowCount","columnCount"]);sourceWs.load("name");
      target.load(["address","values","formulas"]);await context.sync();
      if(source.rowCount!==1||source.columnCount!==1)throw new Error("Select one amount cell only.");
      const sourceValue=source.values[0][0];
      if(typeof sourceValue!=="number"||!Number.isFinite(sourceValue))throw new Error("The selected source cell is not numeric. Select the cell containing the calculated invoice total.");
      const sourceAddress=source.address;const sep=sourceAddress.lastIndexOf("!");
      const sourceLocal=sep>=0?sourceAddress.slice(sep+1):sourceAddress;
      const norm=v=>v.replace(/\$/g,"").replace(/'/g,"").toUpperCase();
      if(sourceWs.name===pendingDestination.sheetName&&norm(sourceLocal)===norm(pendingDestination.address))
        throw new Error("Source and destination are the same cell. Select a different destination.");
      const value=target.values[0][0],existingFormula=target.formulas[0][0];
      if((value!==null&&value!=="")||(existingFormula!==null&&existingFormula!==""))
        throw new Error("Destination "+pendingDestination.address+" already contains data or a formula. Nothing was overwritten.");
      formula="=EVERFREEZE.AMOUNTINWORDS("+sourceAddress+")";
      target.formulas=[[formula]];
      targetLabel=pendingDestination.sheetName+"!"+pendingDestination.address;
      await context.sync();
    });
    setStatus("Done. Live formula inserted in "+targetLabel+": "+formula,"ok");
    pendingDestination=null;
  }catch(e){setStatus(e&&e.message?e.message:String(e),"error");}
  finally{if(button)button.disabled=false;}
}
Office.onReady((info)=>{
  if(info.host===Office.HostType.Excel){
    Office.actions.associate("InsertAmountWordsFormula",startAmountWordsShortcut);
    const cap=document.getElementById("captureDestination");
    const insert=document.getElementById("insertFormula");
    if(cap)cap.addEventListener("click",captureDestination);
    if(insert)insert.addEventListener("click",insertAmountWordsFormula);
  }
});