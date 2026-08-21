import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const [structuredPath, outputPath] = process.argv.slice(2);
if (!structuredPath || !outputPath) {
  throw new Error("Usage: node build_excel.mjs structured.json output.xlsx");
}
const source = JSON.parse(await fs.readFile(structuredPath, "utf8"));
const config = source.config || {};
const sections = config.sections || [{name:"全部内容",title:"全部内容",page_start:1,page_end:999999}];
const contentHeaders = config.columns || ["版块/功能模块","一级功能","二级功能","功能说明","备注"];
const headers = ["PDF页", ...contentHeaders, "最低置信度"];
const wb = Workbook.create();

const info = wb.worksheets.add("识别说明");
info.showGridLines = false;
info.getRange("A1:G1").merge();
info.getRange("A1").values = [["本地 OCR 表格识别结果"]];
info.getRange("A1:G1").format = {fill:"#17365D",font:{bold:true,color:"#FFFFFF",size:16}};
info.getRange("A3:B8").values = [
  ["项目","说明"],
  ["识别方式","RapidOCR 本地推理 + OpenCV 表格线/坐标分栏"],
  ["渲染精度",`${config.dpi || 240} DPI`],
  ["待核对阈值",`${Math.round((config.confidence_threshold ?? 0.8)*100)}%`],
  ["待核对规则","低置信度文字前加【待核对】，并以黄色突出"],
  ["提示","OCR 结果不能替代原件；请结合 PDF 页码复核关键编号和数字"]
];
info.getRange("A3:B3").format={fill:"#D9EAF7",font:{bold:true,color:"#17365D"},borders:{preset:"all",style:"thin",color:"#9EADBA"}};
info.getRange("A4:B8").format={wrapText:true,borders:{preset:"all",style:"thin",color:"#CDD5DD"}};
info.getRange("A3:A8").format.columnWidth=18;
info.getRange("B3:B8").format.columnWidth=72;

for (const section of sections) {
  const sheetName = String(section.name).slice(0,31);
  const sh=wb.worksheets.add(sheetName);
  sh.showGridLines=false;
  sh.getRange("A1:G1").merge();
  sh.getRange("A1").values=[[section.title || section.name]];
  sh.getRange("A1:G1").format={fill:"#17365D",font:{bold:true,color:"#FFFFFF",size:15}};
  sh.getRange("A2:G2").merge();
  sh.getRange("A2").values=[[`PDF 第 ${section.page_start}-${section.page_end} 页；低置信度文字标记为【待核对】。`]];
  sh.getRange("A2:G2").format={fill:"#EAF2F8",font:{color:"#44546A",italic:true}};
  sh.getRange("A4:G4").values=[headers];
  sh.getRange("A4:G4").format={fill:"#5B9BD5",font:{bold:true,color:"#FFFFFF"},horizontalAlignment:"center",wrapText:true,borders:{preset:"all",style:"thin",color:"#8EA9C1"}};
  const values=[];
  const pageRanges=[];
  const hierarchy=[];
  let excelRow=5;
  const pages=source.pages.filter(p=>p.page>=section.page_start && p.page<=section.page_end);
  for (const page of pages) {
    const start=excelRow;
    for (const row of page.rows) {
      values.push([page.page,...row.cells,row.confidence]);
      excelRow++;
    }
    const end=excelRow-1;
    if (end>=start) pageRanges.push([start,end]);
    for (let col=1;col<=3;col++) {
      let segment=null;
      for (let r=start;r<=end+1;r++) {
        const value=r<=end?values[r-5][col]:"__END__";
        if (value) {
          if (segment!==null && r-1>segment) hierarchy.push([col,segment,r-1]);
          segment=r<=end?r:null;
        }
      }
    }
  }
  if (values.length) {
    const last=values.length+4;
    sh.getRange(`A5:G${last}`).values=values;
    sh.getRange(`A5:G${last}`).format={wrapText:true,verticalAlignment:"top",borders:{preset:"all",style:"thin",color:"#D9E1E8"}};
    sh.getRange(`A5:A${last}`).format={horizontalAlignment:"center",verticalAlignment:"center",fill:"#F2F6FA",font:{bold:true,color:"#44546A"},borders:{preset:"all",style:"thin",color:"#D9E1E8"}};
    sh.getRange(`B5:D${last}`).format.fill="#F8FBFD";
    sh.getRange(`G5:G${last}`).format={horizontalAlignment:"center",numberFormat:"0.0%",borders:{preset:"all",style:"thin",color:"#D9E1E8"}};
    sh.getRange(`A5:G${last}`).format.rowHeight=32;
    sh.getRange(`B5:F${last}`).conditionalFormats.add("containsText",{text:"【待核对】",format:{fill:"#FFF2CC",font:{color:"#9C6500",bold:true}}});
    sh.getRange(`G5:G${last}`).conditionalFormats.add("cellIs",{operator:"lessThan",formula:config.confidence_threshold ?? 0.8,format:{fill:"#FCE4D6",font:{color:"#C00000",bold:true}}});
    for (const [s,e] of pageRanges) if (e>s) sh.getRange(`A${s}:A${e}`).merge();
    const letters=["A","B","C","D","E","F","G"];
    for (const [col,s,e] of hierarchy) if (e>s) {
      const value=values[s-5][col];
      sh.getRange(`${letters[col]}${s}:${letters[col]}${e}`).merge();
      sh.getRange(`${letters[col]}${s}`).values=[[value]];
    }
  }
  [9,18,20,24,72,28,13].forEach((width,index)=>sh.getRange(`${String.fromCharCode(65+index)}:${String.fromCharCode(65+index)}`).format.columnWidth=width);
  sh.freezePanes.freezeRows(4);
  sh.freezePanes.freezeColumns(1);
}

const errors=await wb.inspect({kind:"match",searchTerm:"#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",options:{useRegex:true,maxResults:100},summary:"formula errors",maxChars:2000});
if (!errors.ndjson.includes("matched 0")) console.warn(errors.ndjson);
await fs.mkdir(path.dirname(outputPath),{recursive:true});
const file=await SpreadsheetFile.exportXlsx(wb);
await file.save(outputPath);
