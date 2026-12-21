const fs=require('fs'),vm=require('vm'),assert=require('node:assert/strict'),Excel=require('exceljs'),{HyperFormula}=require('hyperformula'),{buildGnbWorkbook}=require('./excel-export');
const src=fs.readFileSync('index.html','utf8'),nodes={};
for(const [,tag,id,rest] of src.matchAll(/<(\w+)[^>]*? id="([^"]+)"([^>]*)>/g))
 nodes[id]={value:rest.match(/value="([^"]*)"/)?.[1]||'',validity:{},style:{},classList:{add(){ }},addEventListener(){}};
nodes.tool.value='auto';
const ctx={document:{getElementById:id=>nodes[id],querySelectorAll:()=>[]}};
vm.createContext(ctx);
vm.runInContext(src.slice(src.indexOf('// ===== CALCULATOR'),src.indexOf('document.querySelectorAll(\'#gnb input')),ctx);
function run(L,dn,group='I',F=3,params={}){
 Object.assign(nodes['soil-type'],{selectedIndex:0,options:[{text:'Грунт '+group,dataset:{group,f:F,k1:group==='I'?1.5:2,k2:group==='I'?1.2:1.35}}]});
 for(const [id,value] of Object.entries({'gnb-length':L,'gnb-dn':dn,'gnb-kr':1,passes:'',feeds:'',flow:'',bMix:'',...params}))nodes[id].value=String(value);
 return vm.runInContext('calculateGNB(); report',ctx);
}
async function test(d,file){
 assert(d,nodes['warn-content'].innerHTML);
 const w=buildGnbWorkbook(Excel,d,vm.runInContext('pminMatrix',ctx));
 const bytes=await w.xlsx.writeBuffer();
 if(file)fs.writeFileSync('private/'+file+'.xlsx',bytes);
 const book=new Excel.Workbook();await book.xlsx.load(bytes);
 const data={};
 book.eachSheet(s=>{data[s.name]=Array.from({length:s.rowCount},(_,r)=>Array.from({length:s.columnCount},(_,c)=>{let v=s.getCell(r+1,c+1).value;return v?.formula?'='+v.formula:v?.hyperlink?v.text:v??null;}))});
 const hf=HyperFormula.buildFromSheets(data,{licenseKey:'gpl-v3',precisionRounding:14});
 book.worksheets.forEach((s,sheet)=>s.eachRow((row,i)=>row.eachCell((c,j)=>{
 if(!c.formula)return;
 const v=hf.getCellValue({sheet,row:i-1,col:j-1});
 assert(typeof c.result==='number'?Math.abs(v-c.result)<1e-6:v===c.result,s.name+c.address+' '+v+' vs '+c.result);
 })));
 hf.setCellContents({sheet:0,row:12,col:1},[[.2]]);
 assert(Math.abs(hf.getCellValue({sheet:0,row:34,col:1})-d.mBent*.2/d.Kr)<1e-4);
 hf.destroy();console.log(d.L,d.dn,d.totalClass,d.Vbr,d.mBent,d.mPoly);
}
(async()=>{
 fs.mkdirSync('private',{recursive:true});
 const d=run(1000,315);
 assert.equal(d.Dbur,473);assert.equal(d.Pt,1050);
 const expansion=.785*(.473**2-.1**2)*3*1100*1.2;
 assert(Math.abs(d.Vbr-(660+expansion*1.5+.473*60*1100/90*1.2))<1e-7);
 await test(d,'GNB-1000-315');
 await test(run(1500,900,'V',7,{passes:'400;800',feeds:'0,45;0,9;1,3',bMix:'10;20;25;30;20;10','gnb-kr':.3}),'GNB-1500-900');
 await test(run(120,315));
 const auto=run(1400,1200,'V',7);
 assert(auto.plan.rows.length>5);
 await test(auto);
 assert(!run(1800,800));await test(run(1800,800,'I',3,{flow:.9}));
 assert(!run(1000,315,'I',3,{passes:'500'}));assert(!run(1000,315,'I',3,{'gnb-kr':.8}));
 assert(!run(1000,315,'VIII+',0));
 console.log('PASS');
})();


