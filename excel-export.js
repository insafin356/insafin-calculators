/* Formula-preserving report. ExcelJS is bundled locally, no external upload. */
function buildGnbWorkbook(ExcelJS, d, matrix) {
 const wb=new ExcelJS.Workbook();wb.creator='INSAFIN';wb.created=new Date();wb.calcProperties.fullCalcOnLoad=true;
 const ws=wb.addWorksheet('Расчёт ГНБ'), ref=wb.addWorksheet('Справочник');
 const url='https://normativ.kontur.ru/document?documentId=500203&moduleId=9';
 ws.columns=[{width:40},{width:32},{width:11},{width:42}];
 const row=(n,a,b,c,e)=>ws.getRow(n).values=[a,b,c,e];
 const formula=(n,f,result)=>ws.getCell('B'+n).value={formula:f,result};
 row(1,'РАСЧЁТ ГНБ');ws.mergeCells('A1:D1');
 row(2,'Подбор установки и потребность в буровом растворе');ws.mergeCells('A2:D2');
 row(3,'Дата формирования',new Date().toLocaleDateString('ru-RU'));ws.mergeCells('B3:D3');
 row(4,'01 / ИСХОДНЫЕ ДАННЫЕ');
 row(5,'Показатель','Значение','Ед. изм.','Основание / пояснение');
 row(6,'Грунт',d.soilText,'','Выбран в калькуляторе');
 row(7,'Группа по буримости',d.group,'','СП 341, приложение И');
 row(8,'Грунтовый коэффициент F',d.F,'','СП 341, таблица Л.1; 0 — не установлен');
 row(9,'Длина перехода L',d.L,'м','Исходные данные проекта');
 row(10,'Наружный диаметр трубы',d.dn,'мм','Исходные данные проекта');
 row(11,'Суммарный крутящий момент ΣM',d.sigmaM,'кН·м','0 — проверка по моменту не выполнена');
 row(12,'Перебур δ',d.deltaPct,'%','СП 341, Л.2; исходный параметр');
 row(13,'Коэффициент потерь Кр',d.Kr,'','СП 341, Л.1; исходный параметр');
 row(14,'Концентрация бентонита',d.cb,'кг/м³','Рецептура раствора; СП 341, Л.4');
 row(15,'Концентрация полимера',d.cp,'кг/м³','Рецептура раствора; СП 341, Л.4');
 row(16,'Голубые ячейки — исходные данные. Расчётные значения связаны формулами.');ws.mergeCells('A16:D16');
 row(17,'02 / ПОДБОР БУРОВОЙ УСТАНОВКИ');row(18,'Показатель','Результат','Ед. изм.','Нормативное основание');
 const descriptions={19:['Диаметр бурового канала Dбур','мм','Таблица 8.3'],20:['Минимальное усилие Pmin','кН','Таблица А.3'],21:['Коэффициент запаса k1','','Таблица А.2'],22:['Требуемая тяга Pт, не менее','кН','А.2.5, формула (А.1)'],23:['Коэффициент запаса k2','','Таблица А.2'],24:['Требуемый момент Mб, не менее','кН·м','А.2.6, формула (А.2)'],25:['Класс по тяге','','Таблица А.1'],26:['Класс по моменту','','Таблица А.1'],27:['Класс по длине','','Таблица А.1'],28:['Класс по диаметру','','Таблица А.1'],29:['РЕКОМЕНДУЕМЫЙ КЛАСС','','Максимум требований; таблица А.1'],33:['Расчётный объём Vбр','м³','Л.2, формула (Л.2)'],34:['Приготовляемый объём Vприг','м³','Л.1, формула (Л.1)'],35:['Потребность в бентоните','кг','Л.4, формула (Л.8)'],36:['Потребность в полимере','кг','Л.4, формула (Л.8)']};
 for(const [n,[label,unit,source]]of Object.entries(descriptions)){row(+n,label,null,unit,'СП 341.1325800.2017, '+source);ws.getCell('D'+n).value={text:'СП 341: '+source,hyperlink:url};}
 formula(19,'ROUNDUP(IF(B10<=200,IF(B9<50,B10*1.2,IF(B9<100,B10*1.3,IF(B9<300,B10*1.4,B10+100))),IF(B10<=599,IF(B9<100,B10*1.3,IF(B9<300,B10*1.4,B10*1.5)),B10+300)),0)',d.Dbur);
 formula(20,"INDEX('Справочник'!B4:H14,MATCH(ROUNDUP(B9,0),'Справочник'!A4:A14,1),MATCH(ROUNDUP(B19,0),'Справочник'!B3:H3,1))",d.Pmin);
 formula(21,"IF(OR(B7=\"I\",B7=\"II\",B7=\"III\"),1.5,IF(OR(B7=\"IV\",B7=\"V\",B7=\"VI\"),2,2.5))",d.k1);
 formula(22,'B20*B21',d.Pt);formula(23,'IF(B21=1.5,1.2,IF(B21=2,1.35,1.5))',d.k2);
 formula(24,'IF(B11>0,B11*B23,"НЕ ПРОВЕРЕН")',d.sigmaM>0?d.Mb:'НЕ ПРОВЕРЕН');
 const rank=(cell,a,b,c)=>`IF(${cell}<=${a},1,IF(${cell}<=${b},2,IF(${cell}<=${c},3,4)))`;
 const ranks=[rank('B22',100,400,2500),`IF(B11>0,${rank('B24',10,30,100)},0)`,rank('B9',250,750,1000),rank('B19',300,1000,1800)];
 [d.cPull,d.cMom,d.cLen,d.cDiam].forEach((v,i)=>formula(25+i,i===1?`IF(B11>0,CHOOSE(${ranks[i]},"МИНИ","МИДИ","МАКСИ","МЕГА"),"НЕ ПРОВЕРЕН")`:`CHOOSE(${ranks[i]},"МИНИ","МИДИ","МАКСИ","МЕГА")`,v.name));
 const max=`MAX(${ranks.join(',')})`;
 formula(29,`IF(OR(B9>2000,B19>2000,B10>1800),"Вне таблицы А.1",CHOOSE(${max},"МИНИ","МИДИ","МАКСИ","МЕГА")&IF(B11>0,""," — ПРЕДВАРИТЕЛЬНО"))`,d.outside?"Вне таблицы А.1":d.totalClass+(d.sigmaM>0?'':' — ПРЕДВАРИТЕЛЬНО'));
 row(30,'Паспорт выбранной установки должен соответствовать всем показателям отдельно.');ws.mergeCells('A30:D30');
 row(31,'03 / БУРОВОЙ РАСТВОР');row(32,'Показатель','Результат','Ед. изм.','Нормативное основание');
 const valid=d.F>0&&d.maxRank<3;
 formula(33,`IF(OR(B8<=0,${max}>=3),"НЕ ПРИМЕНИМО",0.785*(B19/1000)^2*(B9+B9*B12/100)*B8)`,valid?d.Vbr:'НЕ ПРИМЕНИМО');
 for(const [n,f,v]of [[34,'B33*B13',d.Vprig],[35,'B34*B14',d.mBent],[36,'B34*B15',d.mPoly]])formula(n,`IF(ISNUMBER(B33),${f},"НЕ ПРИМЕНИМО")`,valid?v:'НЕ ПРИМЕНИМО');
 if(d.plan){
  const t=wb.addWorksheet('Этапы'),a=d.plan,R="'Расчёт ГНБ'!B",last=4+a.rows.length-2,end=last+2;
  t.columns=[22,12,13,13,11,14,14,12,12,15,14].map(width=>({width}));
  t.mergeCells('A1:K1');t.getCell('A1').value='Л.3   /   '+(a.motor?'Винтовой забойный двигатель':'Гидромонитор')+'   ·   Предварительные параметры, сверить с ППР';
  t.getRow(2).values=['Длина, м',{formula:R+'9*(1+'+R+'12/100)',result:d.L*(1+d.deltaPct/100)},'Калибр ×',a.k,'f пот',1.2];
  t.mergeCells('A3:K3');t.getCell('A3').value={text:'СП 341 • таблицы 8.2, Л.2 • формулы (14), (15), (Л.3)–(Л.8) • голубые ячейки — исходные данные',hyperlink:url};
  t.getRow(4).values=['Этап','Ø, мм','Подача, м³/мин','Скорость, м/ч','Время, ч','Раствор, м³','Приготовить, м³','Бентонит, кг/м³','Полимер, кг/м³','Бентонит, кг','Полимер, кг'];
  a.rows.forEach((r,i)=>{
   const n=i+5,prev=n-1,f=(col,formula,result)=>t.getCell(col+n).value={formula,result};
   t.getRow(n).values=[r.name,r.D,r.Q,r.V,null,null,null,r.B,r.P];
   if(n>=last)f('B',R+'19',r.D);
   if(n===5&&a.autoFlow){
    const q=a.motor?[.7,.8,1,1.5,2]:[.2,.3,.5,.7,1];
    f('C',[300,500,1000,1500,1700].reduceRight((tail,x,j)=>'IF('+R+'9<='+x+','+q[j]+','+tail+')','NA()'),r.Q);
   }
   if(n>5&&n<=last){
    if(!a.manualFeed)f('C',`MAX(B${n}/1000,0.3*0.785*((B${n}/1000)^2-(B${prev}/1000)^2)*${R}8)`,r.Q);
    f('D',`60*C${n}/(0.785*((B${n}/1000)^2-(B${prev}/1000)^2)*${R}8)`,r.V);
   }
   if(n>last)f('C','C'+last,r.Q);
   if(n===last+1)f('D','D'+last+'*$D$2',r.V);
   f('E','$B$2/D'+n,r.h);f('F','E'+n+'*60*C'+n+'*$F$2',r.vol);f('G','F'+n+'*'+R+'13',r.prep);
   if(!a.manualB)f('H',R+'14',r.B);
   if(!a.manualP)f('I',R+'15',r.P);
   f('J',`G${n}*H${n}`,r.bent);f('K',`G${n}*I${n}`,r.poly);
  });
  t.getCell('A'+(end+1)).value='Итого';
  for(const [i,col,val] of [[33,'F',d.Vbr],[34,'G',d.Vprig],[35,'J',d.mBent],[36,'K',d.mPoly]]){
   t.getCell(col+(end+1)).value={formula:'SUM('+col+'5:'+col+end+')',result:val};
   formula(i,`IF(${max}<3,"СМЕНИЛСЯ КЛАСС",'Этапы'!${col}${end+1})`,val);
   ws.getCell('D'+i).value={text:'СП 341: '+['Л.3.5, (Л.7)','Л.1, (Л.1)','Л.4–Л.5, (Л.8)','Л.4–Л.5, (Л.8)'][i-33],hyperlink:url};
  }
  t.eachRow((row,n)=>{row.height=n===4?42:27;row.eachCell(c=>{
   const head=n===1||n===4;
   c.font={name:'Calibri',size:11,bold:head||n>end,color:{argb:head?'FFFFFFFF':'FF18364B'}};
   c.fill={type:'pattern',pattern:'solid',fgColor:{argb:head?'FF18364B':n>end?'FFFFF0CC':typeof c.value==='number'?'FFE1F2FF':'FFF3F6F8'}};
   c.alignment={vertical:'middle',wrapText:true};if(c.formula||typeof c.value==='number')c.numFmt='#,##0.00#';
  })});
  t.pageSetup={paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,printTitlesRow:'1:4'};
  t.views=[{state:'frozen',ySplit:4,showGridLines:false}];
 }
 if(d.custom){ws.getCell('B19').value=d.Dbur;ws.getCell('D19').value='Канал по ППР';}
 if(d.notes?.length){d.notes.forEach((note,i)=>{row(42+i,note);ws.mergeCells('A'+(42+i)+':D'+(42+i));});}


 row(38,'04 / ОБЛАСТЬ ПРИМЕНЕНИЯ');
 row(39,'Для МАКСИ/МЕГА расчёт по Л.3.1–Л.3.5. Параметры и предупреждения относятся к исходному проекту. При смене класса, грунта или схемы проходов выгрузите расчёт заново.');ws.mergeCells('A39:D39');
 row(40,'Основание: СП 341.1325800.2017, приложения А, И, Л и таблица 8.3. Коэффициенты, границы диапазонов и алгоритм перенесены из калькулятора.');ws.mergeCells('A40:D40');
 const signatures=42+(d.notes?.length||0);
 row(signatures,'Составил: ____________________','Проверил: ____________________');ws.mergeCells('B'+signatures+':D'+signatures);
 ref.addRow(['СП 341.1325800.2017 / СПРАВОЧНЫЕ ДАННЫЕ']);ref.mergeCells('A1:H1');
 ref.addRow(['Таблица А.3: минимальное усилие, кН. Границы диапазонов — как в калькуляторе.']);ref.mergeCells('A2:H2');
 ref.addRow(['L от, м / D от, мм',...matrix.diamBounds]);matrix.values.forEach((values,i)=>ref.addRow([matrix.lengthBounds[i],...values]));
 ref.getCell('A16').value={text:'Открыть текст СП 341.1325800.2017',hyperlink:url};ref.mergeCells('A16:H16');
 ref.getCell('A18').value='Таблица 8.3 — диаметр канала; А.1 — классы; А.2 — запасы; А.3 — усилие; приложение И — группы грунтов; Л.1 — F; Л.1–Л.4 — раствор и компоненты.';ref.mergeCells('A18:H19');
 ref.getCell('A21').value='F и концентрации остаются исходными данными. При смене грунта проверьте группу и F. Классификация за пределами таблиц требует отдельного обоснования.';ref.mergeCells('A21:H22');
 ref.columns.forEach((c,i)=>c.width=i===0?25:13);
 for(const sh of [ws,ref]){
  sh.eachRow((r,n)=>{r.height=25;r.eachCell({includeEmpty:true},c=>{c.font={name:'Calibri',size:11,color:{argb:'FF203348'}};c.alignment={vertical:'middle',wrapText:true};c.border={bottom:{style:'hair',color:{argb:'FFD7E0E7'}}};});});
  sh.pageSetup={paperSize:9,orientation:sh===ws?'portrait':'landscape',fitToPage:true,fitToWidth:1,fitToHeight:sh===ws&&signatures>48?0:1,margins:{left:.3,right:.3,top:.4,bottom:.4,header:.15,footer:.15},printArea:sh===ws?'A1:D'+(signatures):'A1:H22'};
  sh.headerFooter.oddFooter='&C&P / &N&RРасчёт ГНБ';sh.views=[{state:'frozen',ySplit:5,showGridLines:false}];
 }
 for(const n of [1,4,17,31,38]){if(n!==1)ws.mergeCells(`A${n}:D${n}`);const c=ws.getCell('A'+n);c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF18364B'}};c.font={name:'Calibri',size:n===1?20:12,bold:true,color:{argb:'FFFFFFFF'}};ws.getRow(n).height=n===1?36:27;}
 for(const n of [5,18,32])ws.getRow(n).eachCell(c=>{c.font={name:'Calibri',size:10,bold:true};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFE2EAF0'}};});
 for(let n=6;n<=15;n++){ws.getCell('B'+n).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFEAF4FB'}};ws.getCell('B'+n).font={name:'Calibri',size:11,color:{argb:'FF155B92'}};}
 for(const n of [22,29,34,35,36])ws.getRow(n).eachCell(c=>{c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFFFF0CC'}};c.font={name:'Calibri',size:11,bold:true,color:{argb:'FF18364B'}};});
 for(let n=8;n<=36;n++)ws.getCell('B'+n).numFmt='#,##0.00';
 for(const n of [9,10,19,20])ws.getCell('B'+n).numFmt='#,##0';

 for(const n of [1,3])ref.getRow(n).eachCell(c=>{c.font={name:'Calibri',size:11,bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF18364B'}};});
 // Keep numeric columns aligned on the decimal separator and units in a separate column.
 const align=(horizontal,wrapText=true,indent=0)=>({horizontal,vertical:'middle',wrapText,...(indent?{indent}:{})});
 const center=align('center'),left=align('left',true,1),right=align('right',false,1);
 ws.eachRow((r,n)=>{
  const header=[1,2,5,18,32].includes(n);
  r.height=header?26:21;
  r.eachCell(c=>{
   if(c.isMerged&&c.master!==c)return;
   if(header)c.alignment=center;
   else if(n===signatures)c.alignment=c.col===1?left:align('right',true,1);
   else if(c.col===3||n===7&&c.col===2||n>=25&&n<=29&&c.col===2)c.alignment=center;
   else if(c.col===2&&n!==6)c.alignment=n===24&&!d.sigmaM?center:right;
   else c.alignment=left;
  });
 });
 for(const n of [4,17,31,38])ws.getRow(n).height=25;
 for(const n of [8,11,12,13,14,15,22,24,29,33,34,35,36])ws.getRow(n).height=32;
 for(const [n,height] of [[1,34],[6,72],[16,23],[30,25],[37,7],[39,42],[40,38],[41,6],[signatures,36]])ws.getRow(n).height=height;
 for(let n=42;n<signatures;n++)ws.getRow(n).height=34;
 ws.pageSetup.printTitlesRow='1:3';
 if(signatures>48)ws.getRow(30).addPageBreak();
 ref.eachRow((r,n)=>r.eachCell(c=>{c.alignment=n>=18?left:center;}));
 ref.getRow(1).height=34;
 ref.getRow(3).height=34;
 for(const sh of wb.worksheets){
  sh.pageSetup.horizontalCentered=true;
  sh.pageSetup.margins={left:.32,right:.32,top:.42,bottom:.48,header:.18,footer:.2};
  sh.headerFooter.oddFooter='&L&A&R&P / &N';
 }
 const stages=wb.getWorksheet('Этапы');
 if(stages){
  stages.pageSetup.printArea='A1:K'+stages.rowCount;
  stages.eachRow((r,n)=>r.eachCell(c=>{
   c.alignment=n===2&&c.col%2===0?right:n<=4?center:c.col===1?left:right;
   if(n>=5&&c.col>=2)c.numFmt=c.col===2?'General':c.col===3?'0.000':'#,##0.00';

  }));
  stages.getRow(4).height=48;
  stages.columns.forEach((c,i)=>c.width=[23,12,14,15,13,16,16,14,14,17,17][i]);
 }
 return wb;
}
async function exportGnbExcel(d,matrix){
 try{const wb=buildGnbWorkbook(ExcelJS,d,matrix);const bytes=await wb.xlsx.writeBuffer();const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));const a=document.createElement('a');a.href=url;a.download='Расчёт_ГНБ_'+new Date().toISOString().slice(0,10)+'.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(url),10000);}catch(e){console.error(e);alert('Не удалось сформировать Excel. Повторите попытку.');}
}
if(typeof module!=='undefined')module.exports={buildGnbWorkbook};
