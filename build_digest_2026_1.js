const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, ExternalHyperlink
} = require("docx");

const path = require("path");
// 默认指向脚本上一级目录（即“NOTE 工作流/”），可用环境变量 PEDS_NOTE_DIR 覆盖
const BASE = process.env.PEDS_NOTE_DIR || path.resolve(__dirname, "..");
const OUT = path.join(BASE, "文献进展更新 2026.1.docx");

// 一、试点 5 个病（2026 年 1 月，已写入 NOTES，仅存档、不再勾选）。源 writeback.py。
const pilot = [
  { name: "胆道闭锁 biliary atresia (BA)", items: [
    {pt:"AI 超声诊断 BA：Meta(9 研究/11006 例)灵敏度~93.8%、特异度~93.2%(AUC 0.94)，可作辅助诊断。", j:"Eur J Radiol(Q1)", d:"2026-01", doi:"10.1016/j.ejrad.2025.112651"},
    {pt:"贝扎贝特 II 期试验(成人自体肝存活者,n=10)：口服 12 周显著降低 ALP 等胆汁淤积指标，或延缓肝移植。", j:"Hepatol Commun(Q1)", d:"2026-01", doi:"10.1097/HC9.0000000000000877"},
    {pt:"196 例：囊性 BA(III型变异)较非囊性预后更好，支持按亚型分层。", j:"Surg Endosc(Q1)", d:"2026-01", doi:"10.1007/s00464-026-12583-1"},
    {pt:"Meta(30 研究/4399 例)：Kasai 术后总胆红素、ALT、GGT 可预测自体肝存活；MMP-7、总胆汁酸待验证。", j:"J Pediatr Gastroenterol Nutr(Q2)", d:"2026-01", doi:"10.1002/jpn3.70355"},
    {pt:"[基础] FDX1 介导“铜死亡”在牛磺胆酸促铜蓄积下加重胆汁淤积性肝损伤。", j:"Cell Death Discov(Q2)", d:"2026-01", doi:"10.1038/s41420-025-02861-7"},
  ]},
  { name: "先天性巨结肠 Hirschsprung disease (HD)", items: [
    {pt:"荧光共聚焦显微镜用于 HD 诊断(快速判断神经节细胞)，提供术中诊断新手段。", j:"J Pediatr Surg(Q2)", d:"2026-01", doi:"10.1016/j.jpedsurg.2026.162973"},
    {pt:"高量中心：全结肠型 HD 行 Swenson 回肠肛管拖出术的早期功能结局。", j:"J Pediatr Surg(Q2)", d:"2026-01", doi:"10.1016/j.jpedsurg.2026.162947"},
    {pt:"比较：经肛 Swenson 式 vs 直肠内拖出术对 HAEC 风险的影响。", j:"PLoS One(Q2)", d:"2026-01", doi:"10.1371/journal.pone.0340813"},
    {pt:"[基础] Xq28 区变异为 HD 男性特异易感因素。", j:"J Surg Res(Q2)", d:"2026-01", doi:"10.1016/j.jss.2025.12.017"},
  ]},
  { name: "肠闭锁 intestinal atresia (IA)", items: [
    {pt:"芬兰登记(1987–2019)：患病率、合并畸形与生存(空回肠 88%、结肠 94%)；母亲胰岛素及丙酸衍生物或增风险。", j:"Acta Paediatr(Q2)", d:"2026-01", doi:"10.1111/apa.70450"},
    {pt:"意大利三学会联合立场文件：新生儿胃肠大手术(含肠闭锁)围术期营养管理建议。", j:"Ital J Pediatr(Q2)", d:"2026-01", doi:"10.1186/s13052-025-02188-0"},
  ]},
  { name: "神经母细胞瘤 neuroblastoma (NB)", items: [
    {pt:"综述：高危 NB 首次复发的现行治疗策略(系统/局部、靶向与免疫)。", j:"Eur J Cancer(Q1)", d:"2026-01", doi:"10.1016/j.ejca.2026.116254"},
    {pt:"INRG 更新报告：免疫治疗时代后较大儿童/AYA NB 预后改善。", j:"Pediatr Blood Cancer(Q2)", d:"2026-01", doi:"10.1002/1545-5017.70124"},
    {pt:"多中心：MRI 肿瘤血供分形维数与高危 NB 化疗反应及无事件生存相关，可作影像预后标志。", j:"Radiol Imaging Cancer(Q2)", d:"2026-01", doi:"10.1148/rycan.250070"},
    {pt:"离体药敏检测补充分子谱用于儿童精准肿瘤学(含高危颅外实体瘤)。", j:"NPJ Precis Oncol(Q1)", d:"2026-01", doi:"10.1038/s41698-025-01266-0"},
    {pt:"[基础] YAP1 增强肾上腺素能型 NB 细胞的间充质型基因表达,参与表型可塑性/耐药。", j:"Cancers(Q2)", d:"2026-01", doi:"10.3390/cancers18030383"},
  ]},
  { name: "肛门直肠畸形 anorectal malformation (ARM)", items: [
    {pt:"肠道管理项目(98 例;功能性便秘 74%/HD 16%/ARM 7%)：约半数 2 年内由灌肠降级为口服泻药(ARM 占比小)。", j:"J Pediatr Surg(Q2)", d:"2026-01", doi:"10.1016/j.jpedsurg.2026.162952"},
  ]},
];

// 二、新增病种的 2026 年 1 月条目（待勾选“添加/不添加”）。
const fresh = [
  { name: "坏死性小肠结肠炎 necrotizing enterocolitis (NEC)", items: [
    {pt:"基于腹部平片的深度学习模型用于新生儿 NEC 早期诊断，效能优于专家阅片。", j:"Eur Radiol（JCR Q1）", d:"2026-01", t:"诊断/AI", doi:"10.1007/s00330-025-12264-y", pmid:"41528473"},
  ]},
  { name: "先天性膈疝 congenital diaphragmatic hernia (CDH)", items: [
    {pt:"系统综述+Meta：大缺损 CDH 的补片修补 vs 自体肌瓣修补比较。", j:"J Pediatr Surg（JCR Q2）", d:"2026-01", t:"SR+MA·手术", doi:"10.1016/j.jpedsurg.2026.162919", pmid:"41539378"},
    {pt:"Meta：CDH 修补术后儿童生活质量（家长/患儿报告结局）。", j:"J Pediatr Surg（JCR Q2）", d:"2026-01", t:"SR+MA·预后", doi:"10.1016/j.jpedsurg.2026.162961", pmid:"41617074"},
  ]},
  { name: "食道闭锁与食管气管瘘 esophageal atresia / tracheoesophageal fistula (EA/TEF)", items: [
    {pt:"系统综述+Meta：EA-TEF 修补术中保留 vs 结扎奇静脉的比较。", j:"J Pediatr Surg（JCR Q2）", d:"2026-01", t:"SR+MA·手术", doi:"10.1016/j.jpedsurg.2026.162929", pmid:"41544813"},
    {pt:"多中心(家长报告)：食道闭锁患儿喂养困难的患病率与危险因素。", j:"J Pediatr Gastroenterol Nutr（JCR Q2）", d:"2026-01", t:"多中心·结局", doi:"10.1002/jpn3.70339", pmid:"41536254"},
    {pt:"土耳其食道闭锁登记(TEAR)按质量指标再分析，评估诊疗质量。", j:"J Pediatr Surg（JCR Q2）", d:"2026-01", t:"多中心·质控", doi:"10.1016/j.jpedsurg.2026.162935", pmid:"41580274"},
  ]},
  { name: "急性阑尾炎 acute appendicitis (AP)", items: [
    {pt:"Meta：重新评估儿童单纯性急性阑尾炎的非手术治疗(NOM)。", j:"JAMA Pediatr（JCR Q1）", d:"2026-01", t:"SR+MA·治疗", doi:"10.1001/jamapediatrics.2025.4091", pmid:"41046476"},
    {pt:"Meta：复杂性小儿阑尾炎术后出院口服家庭抗生素的应用。", j:"World J Pediatr（JCR Q1）", d:"2026-01", t:"SR+MA·治疗", doi:"10.1007/s12519-025-01008-z", pmid:"41591702"},
  ]},
  { name: "便秘 constipation", items: [
    {pt:"Meta：小儿功能性便秘的非药物治疗的有效性与安全性。", j:"BMJ Paediatr Open（JCR Q2）", d:"2026-01", t:"SR+MA·治疗", doi:"10.1136/bmjpo-2025-004235", pmid:"41605533"},
  ]},
  { name: "慢性假性肠梗阻 chronic intestinal pseudo-obstruction (CIPO)", items: [
    {pt:"巨膀胱-小结肠-肠蠕动不良综合征(MMIHS)新生儿期前后的影像表现图谱（CIPO 重要类型）。", j:"Pediatr Radiol（JCR Q2）", d:"2026-01", t:"影像综述·诊断", doi:"10.1007/s00247-026-06526-0", pmid:"41591435"},
    {pt:"[基础·一笔带过] 肠道菌群在慢性肠假性梗阻(CIPO)中的作用，并探讨粪菌移植(FMT)作为治疗选择。", j:"Gut Microbes（JCR Q1）", d:"2026-01", t:"基础/转化", doi:"10.1080/19490976.2025.2610597", pmid:"41503704"},
  ]},
  { name: "胰母细胞瘤 pancreatoblastoma (PBL)", items: [
    {pt:"单中心：放疗对胰母细胞瘤的局部控制效果及预后因素（罕见儿童肿瘤）。", j:"Pediatr Blood Cancer（JCR Q2）", d:"2026-01", t:"单中心·治疗", doi:"10.1002/1545-5017.70022", pmid:"41560590"},
  ]},
];

const BLUE="2E74B5", GREY="7F7F7F", GREEN="2E7D32";
const border={style:BorderStyle.SINGLE,size:1,color:"BFBFBF"};
const borders={top:border,bottom:border,left:border,right:border,insideHorizontal:border,insideVertical:border};
const m={top:60,bottom:60,left:100,right:100};
const COLW=[1500,4600,2500,1300];

function cell(w,children,fill){return new TableCell({width:{size:w,type:WidthType.DXA},margins:m,
  shading:fill?{fill,type:ShadingType.CLEAR,color:"auto"}:undefined,children});}
function headerRow(col0){
  const h=[col0,"文献要点（据 PubMed，自撰总结）","期刊（JCR 分区）· 年月 · 类型","DOI"];
  return new TableRow({tableHeader:true,children:h.map((c,i)=>cell(COLW[i],
    [new Paragraph({children:[new TextRun({text:c,bold:true,color:"FFFFFF",size:18})]})],BLUE))});
}
function entryRow(e,done){
  const basic=e.pt.indexOf("[基础")===0;
  const fill=done?"EFEFEF":(basic?"FBF3E2":undefined);
  const col0 = done
    ? [new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"✓ 已写入",size:16,color:GREEN,bold:true})]})]
    : [new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"☐ 添加  ☐ 不添加",size:16,color:GREY})]})];
  const meta = e.t ? `${e.d} · ${e.t}` : e.d;
  const doiChildren=[new Paragraph({children:[new ExternalHyperlink({link:`https://doi.org/${e.doi}`,children:[new TextRun({text:"DOI",style:"Hyperlink",size:17})]})]})];
  if(e.pmid) doiChildren.push(new Paragraph({children:[new TextRun({text:`PMID ${e.pmid}`,size:14,color:GREY})]}));
  return new TableRow({children:[
    cell(COLW[0],col0,fill),
    cell(COLW[1],[new Paragraph({children:[new TextRun({text:e.pt,size:18})]})],fill),
    cell(COLW[2],[
      new Paragraph({children:[new TextRun({text:e.j,size:17,bold:e.j.indexOf("Q1")>=0})]}),
      new Paragraph({children:[new TextRun({text:meta,size:16,color:GREY})]}),
    ],fill),
    cell(COLW[3],doiChildren,fill),
  ]});
}

const children=[];
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:80},
  children:[new TextRun({text:"小儿外科文献进展更新 · 2026年1月",bold:true,size:32,color:BLUE})]}));
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:40},
  children:[new TextRun({text:"来源 PubMed｜JCR Q1+Q2、排除 Case Report 与政策性、重临床｜一个自然月一份文件",size:18,color:GREY})]}));
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},
  children:[new TextRun({text:"试点 5 病已写入 NOTES（存档、无需勾选）；新增 10 病的 1 月条目待勾选",italics:true,size:18,color:GREY})]}));

const notes=[
  "本文件为 2026 年 1 月完整版：第一节为试点 5 个病（已写入 NOTES，灰底、标“✓ 已写入”，仅供存档）；第二节为本次新增病种的 1 月条目（请勾选）。",
  "纳入 JCR Q1+Q2（Q1 加粗、Q2 普通字体）；已排除 Case Report、政策性/卫生服务类。重临床（手术/诊断/指南），病因/基础每病≤1 条（浅黄底）。",
  "请只在第二节各条“添加/不添加”栏勾选；保存后告诉我，我只把标“添加”的条目写入原文件对应疾病标题下。",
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
