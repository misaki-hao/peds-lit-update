const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, ExternalHyperlink
} = require("docx");

const MONTH = "2026年1月";
const RANGE = "2026/01/01 – 2026/01/31";
const path = require("path");
// 默认指向脚本上一级目录（即“NOTE 工作流/”），可用环境变量 PEDS_NOTE_DIR 覆盖
const BASE = process.env.PEDS_NOTE_DIR || path.resolve(__dirname, "..");
const OUT = path.join(BASE, "文献进展更新 2026.1.docx");

// JCR Q1+Q2、排除 Case Report 与政策性、重临床；要点为自撰精简总结（据 PubMed）
const data = [
  { name: "胆道闭锁 biliary atresia (BA)", items: [
    {pt:"系统综述+Meta(9 研究/11006 例)：基于超声图像的 AI 诊断 BA 灵敏度约 93.8%、特异度约 93.2%(AUC 0.94)，可作辅助诊断工具。",
     j:"Eur J Radiol（JCR Q1）",d:"2026-01",t:"系统综述/Meta·诊断",doi:"10.1016/j.ejrad.2025.112651",pmid:"41499913"},
    {pt:"单中心单臂 II 期试验(n=10，成人自体肝存活者)：贝特类药物贝扎贝特口服 12 周显著降低 ALP 等胆汁淤积指标，或为延缓肝移植的选择。",
     j:"Hepatol Commun（JCR Q1）",d:"2026-01",t:"II 期临床试验·治疗",doi:"10.1097/HC9.0000000000000877",pmid:"41493848"},
    {pt:"196 例回顾：囊性 BA(III型变异)较非囊性预后更好，支持按 BA 亚型进行预后分层。",
     j:"Surg Endosc（JCR Q1）",d:"2026-01",t:"回顾性队列·预后",doi:"10.1007/s00464-026-12583-1",pmid:"41575543"},
    {pt:"系统综述+Meta(30 研究/4399 例)：Kasai 术后总胆红素、ALT、GGT 可用于预测自体肝存活；MMP-7、总胆汁酸价值待进一步验证。",
     j:"J Pediatr Gastroenterol Nutr（JCR Q2）",d:"2026-01",t:"系统综述/Meta·预后",doi:"10.1002/jpn3.70355",pmid:"41608995"},
    {pt:"[基础·一笔带过] FDX1 介导的“铜死亡”在牛磺胆酸促铜蓄积下加重胆汁淤积性肝损伤，为胆汁淤积机制提供新视角。",
     j:"Cell Death Discov（JCR Q2）",d:"2026-01",t:"基础",doi:"10.1038/s41420-025-02861-7",pmid:"41513631"},
  ]},
  { name: "先天性巨结肠 Hirschsprung disease (HD)", items: [
    {pt:"可行性研究：荧光共聚焦显微镜用于 HD 术中/病理诊断(快速判断有无神经节细胞)，为术中诊断提供新手段。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"可行性·诊断",doi:"10.1016/j.jpedsurg.2026.162973",pmid:"41621586"},
    {pt:"高量转诊中心：全结肠型 HD 行 Swenson 回肠肛管拖出术的早期功能结局——为全结肠型术式选择补充证据。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"回顾性·手术",doi:"10.1016/j.jpedsurg.2026.162947",pmid:"41611075"},
    {pt:"比较研究：经肛 Swenson 式 vs 直肠内拖出术对巨结肠相关小肠结肠炎(HAEC)风险的影响，比较不同术式的并发症风险。",
     j:"PLoS One（JCR Q2）",d:"2026-01",t:"比较研究·手术",doi:"10.1371/journal.pone.0340813",pmid:"41505435"},
    {pt:"[基础·一笔带过] Xq28 区变异是 HD 的男性特异易感因素，为 HD 遗传机制与性别差异提供线索。",
     j:"J Surg Res（JCR Q2）",d:"2026-01",t:"基础/遗传",doi:"10.1016/j.jss.2025.12.017",pmid:"41534244"},
  ]},
  { name: "肠闭锁 intestinal atresia (IA)", items: [
    {pt:"芬兰登记(1987–2019)：肠闭锁患病率、合并畸形与生存(空回肠闭锁 88%、结肠闭锁 94%)；母亲胰岛素及丙酸衍生物用药或增加风险。",
     j:"Acta Paediatr（JCR Q2）",d:"2026-01",t:"人群登记·结局",doi:"10.1111/apa.70450",pmid:"41532961"},
    {pt:"意大利三学会(新生儿/小儿外科/儿科营养)联合立场文件：新生儿胃肠道大手术(含肠闭锁)的围手术期营养管理建议。",
     j:"Ital J Pediatr（JCR Q2）",d:"2026-01",t:"立场文件/临床指导·营养",doi:"10.1186/s13052-025-02188-0",pmid:"41519795"},
  ]},
  { name: "神经母细胞瘤 neuroblastoma (NB)", items: [
    {pt:"综述：高危神经母细胞瘤首次复发的现行治疗策略(复发后系统/局部治疗、靶向与免疫治疗选择)。",
     j:"Eur J Cancer（JCR Q1）",d:"2026-01",t:"综述·治疗",doi:"10.1016/j.ejca.2026.116254",pmid:"41643518"},
    {pt:"INRG 数据更新报告：免疫治疗时代后，较大儿童/青少年及青年(AYA)神经母细胞瘤的预后改善——临床特征与结局更新。",
     j:"Pediatr Blood Cancer（JCR Q2）",d:"2026-01",t:"多中心·结局",doi:"10.1002/1545-5017.70124",pmid:"41546455"},
    {pt:"多中心：常规 MRI 的肿瘤血供分形维数与高危 NB 的化疗反应及无事件生存相关，可作影像预后标志。",
     j:"Radiol Imaging Cancer（JCR Q2）",d:"2026-01",t:"多中心·影像/预后",doi:"10.1148/rycan.250070",pmid:"41384821"},
    {pt:"离体药物敏感性检测补充分子谱用于儿童精准肿瘤学(含高危颅外实体瘤)，为功能性精准用药提供依据。",
     j:"NPJ Precis Oncol（JCR Q1）",d:"2026-01",t:"转化·精准治疗",doi:"10.1038/s41698-025-01266-0",pmid:"41520034"},
    {pt:"[基础·一笔带过] YAP1 增强人肾上腺素能型 NB 细胞的间充质型基因表达，参与 NB 表型可塑性/耐药。",
     j:"Cancers (Basel)（JCR Q2）",d:"2026-01",t:"基础",doi:"10.3390/cancers18030383",pmid:"41681855"},
  ]},
  { name: "肛门直肠畸形 anorectal malformation (ARM)", items: [
    {pt:"肠道管理项目(2020–2024，98 例；功能性便秘 74%、HD 16%、ARM 7%)：约半数 2 年内由灌肠降级为口服泻药；为含 ARM 患儿的排便管理与降级时机提供参考。（注：ARM 仅占 7%）",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"回顾性·排便管理",doi:"10.1016/j.jpedsurg.2026.162952",pmid:"41619839"},
  ]},
];

const BLUE="2E74B5", GREY="7F7F7F";
const border={style:BorderStyle.SINGLE,size:1,color:"BFBFBF"};
const borders={top:border,bottom:border,left:border,right:border,insideHorizontal:border,insideVertical:border};
const m={top:60,bottom:60,left:100,right:100};
const COLW=[1300,4800,2500,1300];

function cell(w,children,fill){return new TableCell({width:{size:w,type:WidthType.DXA},margins:m,
  shading:fill?{fill,type:ShadingType.CLEAR,color:"auto"}:undefined,children});}
function headerRow(){
  const h=["保留/删除","文献要点（据 PubMed，自撰总结）","期刊（JCR 分区）· 年月 · 类型","DOI"];
  return new TableRow({tableHeader:true,children:h.map((c,i)=>cell(COLW[i],
    [new Paragraph({children:[new TextRun({text:c,bold:true,color:"FFFFFF",size:18})]})],BLUE))});
}
function entryRow(e){
  const basic=e.pt.indexOf("[基础")===0;
  const fill=basic?"FBF3E2":undefined;
  return new TableRow({children:[
    cell(COLW[0],[new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"☐ 留  ☐ 删",size:16,color:GREY})]})],fill),
    cell(COLW[1],[new Paragraph({children:[new TextRun({text:e.pt,size:18})]})],fill),
    cell(COLW[2],[
      new Paragraph({children:[new TextRun({text:e.j,size:17,bold:e.j.indexOf("Q1")>=0})]}),
      new Paragraph({children:[new TextRun({text:`${e.d} · ${e.t}`,size:16,color:GREY})]}),
    ],fill),
    cell(COLW[3],[
      new Paragraph({children:[new ExternalHyperlink({link:`https://doi.org/${e.doi}`,children:[new TextRun({text:"DOI",style:"Hyperlink",size:17})]})]}),
      new Paragraph({children:[new TextRun({text:`PMID ${e.pmid}`,size:14,color:GREY})]}),
    ],fill),
  ]});
}

const children=[];
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:80},
  children:[new TextRun({text:`小儿外科文献进展更新 · ${MONTH}`,bold:true,size:32,color:BLUE})]}));
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:40},
  children:[new TextRun({text:`检索范围 ${RANGE}（发表日期）｜来源 PubMed｜JCR Q1+Q2、排除 Case Report 与政策性、重临床`,size:18,color:GREY})]}));
children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},
  children:[new TextRun({text:"本次为试点（5 个疾病）· 按自然月更新",italics:true,size:18,color:GREY})]}));

const notes=[
  "以下文献据 PubMed 检索所得，每条附 DOI 链接；要点为自撰精简总结，非原文摘要。",
  "纳入 JCR Q1+Q2（Q1 加粗、Q2 普通字体）；已排除 Case Report、政策性/卫生服务类(医疗差异、社会脆弱性指数、协作组织模式等)。临床诊疗/营养立场文件保留。",
  "JCR 分区为模型尽力判定（截至 2024/2025 JCR），仅供核对。",
  "按月切片后单月命中较少：肠闭锁本月 2 条、肛门直肠畸形仅 1 条(且 ARM 占比小)，如实呈现、不补凑；病因/基础每病≤1 条(浅黄底)。",
  "请在每条“保留/删除”栏标注；保存后告诉我，我再把保留项写入原文件对应疾病标题下。",
];
notes.forEach(n=>children.push(new Paragraph({spacing:{after:60},children:[new TextRun({text:"• "+n,size:18})]})));
children.push(new Paragraph({spacing:{after:120},children:[new TextRun("")]}));

data.forEach(dis=>{
  children.push(new Paragraph({heading:HeadingLevel.HEADING_2,spacing:{before:160,after:80},
    children:[new TextRun({text:dis.name,bold:true,size:24,color:BLUE})]}));
  const rows=[headerRow()]; dis.items.forEach(e=>rows.push(entryRow(e)));
  children.push(new Table({width:{size:9900,type:WidthType.DXA},columnWidths:COLW,borders,rows}));
});
children.push(new Paragraph({spacing:{before:240},
  children:[new TextRun({text:"数据来源：PubMed (https://pubmed.ncbi.nlm.nih.gov/)。每篇 DOI 链接见上表。",size:16,color:GREY})]}));

const doc=new Document({styles:{default:{document:{run:{font:"Arial",size:18}}}},
  sections:[{properties:{page:{size:{width:12240,height:15840},margin:{top:1080,right:1080,bottom:1080,left:1080}}},children}]});
Packer.toBuffer(doc).then(b=>{fs.writeFileSync(OUT,b);console.log("written:",OUT,b.length,"bytes");});
