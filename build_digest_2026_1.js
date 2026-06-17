const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, ExternalHyperlink
} = require("docx");

const BASE = process.env.PEDS_NOTE_DIR || path.resolve(__dirname, "..");
const OUT = path.join(BASE, "文献进展更新 2026.1.docx");

// 一、试点 5 个病（已写入 NOTES，存档、不再勾选）。要点=方法+结论；分区据官方 JCR 表。
const pilot = [
  { name: "胆道闭锁 biliary atresia (BA)", items: [
    {pt:"系统综述+Meta(9研究/11006例)：基于影像的 AI 识别胆道闭锁灵敏度约93.8%、特异度约93.2%(AUC0.94)，准确度优于传统影像，可作辅助诊断。", j:"Eur J Radiol（JCR Q1）", doi:"10.1016/j.ejrad.2025.112651"},
    {pt:"前瞻 II 期试验(n=10，自体肝存活成人)：贝扎贝特口服显著降低 ALP 等胆汁淤积指标，提示可减轻胆汁淤积、或延缓肝移植。", j:"Hepatol Commun（JCR Q1）", doi:"10.1097/HC9.0000000000000877"},
    {pt:"回顾性分析(196例 III型 BA)：囊性 BA 预后优于非囊性，支持按亚型进行预后分层。", j:"Surg Endosc（JCR Q1）", doi:"10.1007/s00464-026-12583-1"},
    {pt:"系统综述+Meta(30研究/4399例)：总胆红素、ALT、GGT 可预测 Kasai 术后自体肝存活，MMP-7 与总胆汁酸价值待验证。", j:"J Pediatr Gastroenterol Nutr（JCR Q1）", doi:"10.1002/jpn3.70355"},
    {pt:"[基础] FDX1 介导的“铜死亡”在牛磺胆酸促铜蓄积下加重胆汁淤积性肝损伤，为发病机制提供新视角。", j:"Cell Death Discov（JCR Q1）", doi:"10.1038/s41420-025-02861-7"},
  ]},
  { name: "先天性巨结肠 Hirschsprung disease (HD)", items: [
    {pt:"可行性研究：荧光共聚焦显微镜可快速判断肠壁有无神经节细胞，为巨结肠术中/病理诊断提供新手段。", j:"J Pediatr Surg（JCR Q1）", doi:"10.1016/j.jpedsurg.2026.162973"},
    {pt:"单中心回顾(高量转诊中心)：报告全结肠型巨结肠 Swenson 回肠肛管拖出术的早期功能结局，为该型术式选择补充证据。", j:"J Pediatr Surg（JCR Q1）", doi:"10.1016/j.jpedsurg.2026.162947"},
    {pt:"比较研究：评估经肛 Swenson 式 vs 直肠内拖出术对巨结肠相关小肠结肠炎(HAEC)风险的影响。", j:"PLoS One（JCR Q2）", doi:"10.1371/journal.pone.0340813"},
    {pt:"[基础] 遗传研究：Xq28 区变异是巨结肠的男性特异易感因素，或可解释短段型的男性高发。", j:"J Surg Res（JCR Q2）", doi:"10.1016/j.jss.2025.12.017"},
  ]},
  { name: "肠闭锁 intestinal atresia (IA)", items: [
    {pt:"芬兰全国登记(1987–2019)：报告肠闭锁患病率/合并畸形/生存(空回肠88%、结肠94%)；母亲胰岛素及丙酸衍生物用药或为危险因素。", j:"Acta Paediatr（JCR Q2）", doi:"10.1111/apa.70450"},
    {pt:"意大利三学会联合立场文件：给出新生儿胃肠道大手术(含肠闭锁)围术期营养管理建议，强调避免长期禁食、及时合理营养支持。", j:"Ital J Pediatr（JCR Q1）", doi:"10.1186/s13052-025-02188-0"},
  ]},
  { name: "神经母细胞瘤 neuroblastoma (NB)", items: [
    {pt:"综述：高危神经母细胞瘤(>50%会复发)首次复发的治疗策略(系统/局部、靶向与免疫)；复发后4年总生存约20%，部分仍可长期存活。", j:"Eur J Cancer（JCR Q1）", doi:"10.1016/j.ejca.2026.116254"},
    {pt:"INRG 多中心数据更新：免疫治疗时代后较大儿童/青少年及青年(AYA)神经母细胞瘤生存改善，并探讨区分预后的年龄切点。", j:"Pediatr Blood Cancer（JCR Q2）", doi:"10.1002/1545-5017.70124"},
    {pt:"多中心：常规 MRI 肿瘤血供分形维数与高危 NB 化疗反应及无事件生存相关，可作影像预后标志物。", j:"Radiol Imaging Cancer（JCR Q1）", doi:"10.1148/rycan.250070"},
    {pt:"转化研究：离体(ex vivo)药敏筛选可补充分子谱，为儿童高危颅外实体瘤(含 NB)复发时精准用药提供快速依据。", j:"NPJ Precis Oncol（JCR Q1）", doi:"10.1038/s41698-025-01266-0"},
    {pt:"[基础] YAP1 增强肾上腺素能型 NB 细胞的间充质型基因表达，参与表型可塑性与复发相关耐药。", j:"Cancers（JCR Q2）", doi:"10.3390/cancers18030383"},
  ]},
  { name: "肛门直肠畸形 anorectal malformation (ARM)", items: [
    {pt:"回顾性研究(肠道管理项目)：约半数患儿可在随访中由灌肠降级为口服泻药，并识别成功降级的预测因素(队列中 ARM 占比小)。", j:"J Pediatr Surg（JCR Q1）", doi:"10.1016/j.jpedsurg.2026.162952"},
  ]},
];

// 二、新增病种的 2026 年 1 月条目（待勾选“添加/不添加”）。
const fresh = [
  { name: "坏死性小肠结肠炎 necrotizing enterocolitis (NEC)", items: [
    {pt:"回顾性开发并验证基于腹部平片的深度学习模型，早期诊断新生儿 NEC 的效能优于专家阅片。", j:"Eur Radiol（JCR Q1）", t:"诊断/AI", doi:"10.1007/s00330-025-12264-y", pmid:"41528473"},
  ]},
  { name: "先天性膈疝 congenital diaphragmatic hernia (CDH)", items: [
    {pt:"系统综述+Meta：比较大缺损 CDH 的补片修补与自体肌瓣修补的结局，为术式选择提供证据。", j:"J Pediatr Surg（JCR Q1）", t:"SR+MA·手术", doi:"10.1016/j.jpedsurg.2026.162919", pmid:"41539378"},
    {pt:"Meta：汇总 CDH 修补术后儿童生活质量(家长/患儿报告)，提示部分维度受损、需长期随访。", j:"J Pediatr Surg（JCR Q1）", t:"SR+MA·预后", doi:"10.1016/j.jpedsurg.2026.162961", pmid:"41617074"},
  ]},
  { name: "食道闭锁与食管气管瘘 esophageal atresia / tracheoesophageal fistula (EA/TEF)", items: [
    {pt:"系统综述+Meta：比较 EA-TEF 修补术中保留 vs 结扎奇静脉的结局差异。", j:"J Pediatr Surg（JCR Q1）", t:"SR+MA·手术", doi:"10.1016/j.jpedsurg.2026.162929", pmid:"41544813"},
    {pt:"多中心(家长报告)：食道闭锁患儿喂养困难常见，识别其患病率与危险因素。", j:"J Pediatr Gastroenterol Nutr（JCR Q1）", t:"多中心·结局", doi:"10.1002/jpn3.70339", pmid:"41536254"},
    {pt:"多中心：基于质量指标再分析土耳其食道闭锁登记(TEAR)，评估诊疗质量并识别改进点。", j:"J Pediatr Surg（JCR Q1）", t:"多中心·质控", doi:"10.1016/j.jpedsurg.2026.162935", pmid:"41580274"},
  ]},
  { name: "急性阑尾炎 acute appendicitis (AP)", items: [
    {pt:"Meta：重新评估儿童单纯性阑尾炎的非手术治疗(NOM)，提示对部分患儿可行但有复发风险。", j:"JAMA Pediatr（JCR Q1）", t:"SR+MA·治疗", doi:"10.1001/jamapediatrics.2025.4091", pmid:"41046476"},
    {pt:"Meta：评估复杂性小儿阑尾炎术后出院口服家庭抗生素的疗效与安全性。", j:"World J Pediatr（JCR Q1）", t:"SR+MA·治疗", doi:"10.1007/s12519-025-01008-z", pmid:"41591702"},
  ]},
  { name: "便秘 constipation", items: [
    {pt:"Meta：评估小儿功能性便秘非药物治疗的有效性与安全性。", j:"BMJ Paediatr Open（JCR Q2）", t:"SR+MA·治疗", doi:"10.1136/bmjpo-2025-004235", pmid:"41605533"},
  ]},
  { name: "慢性假性肠梗阻 chronic intestinal pseudo-obstruction (CIPO)", items: [
    {pt:"影像综述：系统梳理巨膀胱-小结肠-肠蠕动不良综合征(MMIHS)新生儿期前后的影像表现。", j:"Pediatr Radiol（JCR Q2）", t:"影像综述·诊断", doi:"10.1007/s00247-026-06526-0", pmid:"41591435"},
    {pt:"[基础] 探讨肠道菌群在慢性肠假性梗阻(CIPO)中的作用，并提出粪菌移植(FMT)作为治疗方向。", j:"Gut Microbes（JCR Q1）", t:"基础/转化", doi:"10.1080/19490976.2025.2610597", pmid:"41503704"},
  ]},
  { name: "胰母细胞瘤 pancreatoblastoma (PBL)", items: [
    {pt:"单中心：放疗可改善胰母细胞瘤的局部控制，并分析其预后因素。", j:"Pediatr Blood Cancer（JCR Q2）", t:"单中心·治疗", doi:"10.1002/1545-5017.70022", pmid:"41560590"},
  ]},
];

const BLUE="2E74B5", GREY="7F7F7F", GREEN="2E7D32";
const border={style:BorderStyle.SINGLE,size:1,color:"BFBFBF"};
const borders={top:border,bottom:border,left:border,right:border,insideHorizontal:border,insideVertical:border};
const m={top:60,bottom:60,left:100,right:100};
const COLW=[1500,4900,2200,1300];

function cell(w,children,fill){return new TableCell({width:{size:w,type:WidthType.DXA},margins:m,
  shading:fill?{fill,type:ShadingType.CLEAR,color:"auto"}:undefined,children});}
function headerRow(col0){
  const h=[col0,"文献要点：简略方法+研究结论（据 PubMed）","期刊（JCR 分区）· 类型","DOI"];
  return new TableRow({tableHeader:true,children:h.map((c,i)=>cell(COLW[i],
    [new Paragraph({children:[new TextRun({text:c,bold:true,color:"FFFFFF",size:18})]})],BLUE))});
}
function entryRow(e,done){
  const basic=e.pt.indexOf("[基础")===0;
  const fill=done?"EFEFEF":(basic?"FBF3E2":undefined);
  const col0 = done
    ? [new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"✓ 已写入",size:16,color:GREEN,bold:true})]})]
    : [new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"☐ 添加  ☐ 不添加",size:16,color:GREY})]})];
  const col2=[new Paragraph({children:[new TextRun({text:e.j,size:17,bold:e.j.indexOf("Q1")>=0})]})];
  if(e.t) col2.push(new Paragraph({children:[new TextRun({text:e.t,size:16,color:GREY})]}));
  const doiChildren=[new Paragraph({children:[new ExternalHyperlink({link:`https://doi.org/${e.doi}`,children:[new TextRun({text:"DOI",style:"Hyperlink",size:17})]})]})];
  if(e.pmid) doiChildren.push(new Paragraph({children:[new TextRun({text:`PMID ${e.pmid}`,size:14,color:GREY})]}));
  return new TableRow({children:[
    cell(COLW[0],col0,fill),
    cell(COLW[1],[new Paragraph({children:[new TextRun({text:e.pt,size:18})]})],fill),
    cell(COLW[2],col2,fill),
    cell(COLW[3],doiChildren,fill),
  ]});
}

const children=[];
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:80},
  children:[new TextRun({text:"小儿外科文献进展更新 · 2026年1月",bold:true,size:32,color:BLUE})]}));
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:40},
  children:[new TextRun({text:"来源 PubMed｜JCR Q1+Q2（据 2025JCRIF/2024 JIF）、排除 Case Report 与政策性、重临床｜要点=方法+结论",size:18,color:GREY})]}));
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},
  children:[new TextRun({text:"试点 5 病已写入 NOTES（存档、无需勾选）；新增病种的 1 月条目待勾选",italics:true,size:18,color:GREY})]}));

const notes=[
  "本文件为 2026 年 1 月完整版：第一节为试点 5 个病（已写入 NOTES，灰底、标“✓ 已写入”，仅供存档）；第二节为新增病种的 1 月条目（请勾选）。",
  "要点=简略研究方法+研究结论（据 PubMed 摘要/标题，非原文照搬，不编造）。纳入 JCR Q1+Q2（Q1 加粗、Q2 普通字体）；病因/基础每病≤1 条（浅黄底）。",
  "请只在第二节各条“添加/不添加”栏勾选；保存后告诉我，我只把标“添加”的条目按小节写入原文件对应疾病的病因/诊断/治疗等小节。",
];
notes.forEach(n=>children.push(new Paragraph({spacing:{after:60},children:[new TextRun({text:"• "+n,size:18})]})));
children.push(new Paragraph({spacing:{after:80},children:[new TextRun("")]}));

function section(title, list, done, col0){
  children.push(new Paragraph({spacing:{before:120,after:80},
    children:[new TextRun({text:title,bold:true,size:26,color:BLUE})]}));
  list.forEach(dis=>{
    children.push(new Paragraph({heading:HeadingLevel.HEADING_3,spacing:{before:120,after:60},
      children:[new TextRun({text:dis.name,bold:true,size:22,color:BLUE})]}));
    const rows=[headerRow(col0)]; dis.items.forEach(e=>rows.push(entryRow(e,done)));
    children.push(new Table({width:{size:9900,type:WidthType.DXA},columnWidths:COLW,borders,rows}));
  });
}

const pilotN = pilot.reduce((s,d)=>s+d.items.length,0);
const freshN = fresh.reduce((s,d)=>s+d.items.length,0);
section(`一、试点 5 个病（${pilotN} 条，已写入 NOTES · 存档）`, pilot, true, "状态");
children.push(new Paragraph({spacing:{before:120},children:[new TextRun("")]}));
section(`二、新增病种 · 2026 年 1 月（${freshN} 条，请勾选）`, fresh, false, "添加/不添加");

children.push(new Paragraph({spacing:{before:240},
  children:[new TextRun({text:"数据来源：PubMed (https://pubmed.ncbi.nlm.nih.gov/)。每篇 DOI 链接见上表。",size:16,color:GREY})]}));

const doc=new Document({styles:{default:{document:{run:{font:"Arial",size:18}}}},
  sections:[{properties:{page:{size:{width:12240,height:15840},margin:{top:1080,right:1080,bottom:1080,left:1080}}},children}]});
Packer.toBuffer(doc).then(b=>{fs.writeFileSync(OUT,b);console.log("written:",OUT,"pilot",pilotN,"fresh",freshN,b.length,"bytes");});
