const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, ExternalHyperlink
} = require("docx");

const path = require("path");
// 默认指向脚本上一级目录（即“NOTE 工作流/”），可用环境变量 PEDS_NOTE_DIR 覆盖
const BASE = process.env.PEDS_NOTE_DIR || path.resolve(__dirname, "..");
// 一个自然月一份文件。要点为自撰精简总结（据 PubMed）。JCR Q1+Q2、排除 Case Report 与政策性、重临床、病因/基础每病≤1 条。
// 每条带 d=YYYY-MM；生成时按目标月份筛选。Pediatr Surg Int 按 Q2（用户判定）。
const data = [
  { name: "坏死性小肠结肠炎 necrotizing enterocolitis (NEC)", items: [
    {pt:"基于腹部平片的深度学习模型用于新生儿 NEC 早期诊断，效能优于专家阅片。",
     j:"Eur Radiol（JCR Q1）",d:"2026-01",t:"诊断/AI",doi:"10.1007/s00330-025-12264-y",pmid:"41528473"},
    {pt:"系统综述+Meta：红细胞输注与 NEC 临床恶化的相关性证据评估（输血相关 NEC）。",
     j:"Ann Med（JCR Q1）",d:"2026-05",t:"SR+MA·并发症",doi:"10.1080/07853890.2026.2675123",pmid:"42177762"},
    {pt:"Meta(11 研究)：极早产儿纯人乳喂养对预防 NEC 的效果与异质性。",
     j:"Front Nutr（JCR Q2）",d:"2026-05",t:"SR+MA·预防",doi:"10.3389/fnut.2026.1768141",pmid:"42245555"},
    {pt:"Meta：早产儿 NEC 后远期神经发育结局（脑损伤/神经发育障碍风险升高）。",
     j:"Front Neurosci（JCR Q2）",d:"2026-05",t:"SR+MA·预后",doi:"10.3389/fnins.2026.1794548",pmid:"42200038"},
    {pt:"细化外科 NEC 处理流程：分析临床因素对剖腹手术风险的影响，为自发性肠穿孔/外科 NEC 的手术决策提供分层依据。",
     j:"J Surg Res（JCR Q2）",d:"2026-06",t:"回顾·手术",doi:"10.1016/j.jss.2026.03.119",pmid:"42269505"},
    {pt:"[基础·一笔带过] REGγ 经 TGF-β/Smad3 通路将炎症与纤维化相连，参与 NEC 后肠狭窄形成。",
     j:"Am J Pathol（JCR Q1）",d:"2026-06",t:"基础",doi:"10.1016/j.ajpath.2026.05.003",pmid:"42270073"},
  ]},
  { name: "先天性膈疝 congenital diaphragmatic hernia (CDH)", items: [
    {pt:"系统综述+Meta：大缺损 CDH 的补片修补 vs 自体肌瓣修补比较。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"SR+MA·手术",doi:"10.1016/j.jpedsurg.2026.162919",pmid:"41539378"},
    {pt:"Meta：CDH 修补术后儿童生活质量（家长/患儿报告结局）。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"SR+MA·预后",doi:"10.1016/j.jpedsurg.2026.162961",pmid:"41617074"},
    {pt:"系统综述+对比 Meta：新生儿 CDH 补片修补中生物补片 vs 合成补片的比较。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-02",t:"SR+MA·手术",doi:"10.1016/j.jpedsurg.2026.162926",pmid:"41690378"},
    {pt:"回顾性队列(237 中心/29499 例 ECLS)：体外生命支持的中心例数与 CDH 新生儿病死率的关系（中心容量效应）。",
     j:"J Pediatr（JCR Q1）",d:"2026-03",t:"多中心·结局",doi:"10.1016/j.jpeds.2026.115062",pmid:"41831781"},
    {pt:"随机交叉试验(NAN-C)：神经调节辅助通气(NAVA)用于 CDH 新生儿的通气管理。",
     j:"Eur J Pediatr（JCR Q2）",d:"2026-04",t:"RCT·通气",doi:"10.1007/s00431-026-06888-5",pmid:"41954787"},
  ]},
  { name: "食道闭锁与食管气管瘘 esophageal atresia / tracheoesophageal fistula (EA/TEF)", items: [
    {pt:"系统综述+Meta：EA-TEF 修补术中保留 vs 结扎奇静脉的比较。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"SR+MA·手术",doi:"10.1016/j.jpedsurg.2026.162929",pmid:"41544813"},
    {pt:"多中心(家长报告)：食道闭锁患儿喂养困难的患病率与危险因素。",
     j:"J Pediatr Gastroenterol Nutr（JCR Q2）",d:"2026-01",t:"多中心·结局",doi:"10.1002/jpn3.70339",pmid:"41536254"},
    {pt:"土耳其食道闭锁登记(TEAR)按质量指标再分析，评估诊疗质量。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-01",t:"多中心·质控",doi:"10.1016/j.jpedsurg.2026.162935",pmid:"41580274"},
    {pt:"Meta：EA/TEF 修补术后儿童生活质量及其各维度。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-02",t:"SR+MA·预后",doi:"10.1016/j.jpedsurg.2026.163009",pmid:"41687762"},
    {pt:"前瞻系列(58 例)：胸腔镜修补 C 型食道闭锁的“意面式(spaghetti)”分离技术，评估其安全性与有效性。",
     j:"Surg Endosc（JCR Q1）",d:"2026-03",t:"前瞻·手术",doi:"10.1007/s00464-026-12738-0",pmid:"42257922"},
  ]},
  { name: "急性阑尾炎 acute appendicitis (AP)", items: [
    {pt:"Meta：重新评估儿童单纯性急性阑尾炎的非手术治疗(NOM)。",
     j:"JAMA Pediatr（JCR Q1）",d:"2026-01",t:"SR+MA·治疗",doi:"10.1001/jamapediatrics.2025.4091",pmid:"41046476"},
    {pt:"Meta：复杂性小儿阑尾炎术后出院口服家庭抗生素的应用。",
     j:"World J Pediatr（JCR Q1）",d:"2026-01",t:"SR+MA·治疗",doi:"10.1007/s12519-025-01008-z",pmid:"41591702"},
    {pt:"Meta：单纯性阑尾炎早期 vs 延迟阑尾切除（手术时机）。",
     j:"J Trauma Acute Care Surg（JCR Q1）",d:"2026-02",t:"SR+MA·手术",doi:"10.1097/TA.0000000000004906",pmid:"41636758"},
    {pt:"WSES 2025 版耶路撒冷指南：急性阑尾炎的诊断与治疗（全球权威更新，含成人及儿童）。",
     j:"JAMA Surg（JCR Q1）",d:"2026-03",t:"指南",doi:"10.1001/jamasurg.2025.6218",pmid:"41604201"},
    {pt:"Meta：床旁超声(POCUS)诊断小儿阑尾炎的准确性。",
     j:"Arch Dis Child（JCR Q1）",d:"2026-04",t:"SR+MA·诊断",doi:"10.1136/archdischild-2025-328953",pmid:"41106830"},
    {pt:"APSA 循证委员会系统综述：儿童复杂性阑尾炎的间隔阑尾切除(interval appendectomy)实践。",
     j:"Pediatr Surg Int（JCR Q2）",d:"2026-04",t:"系统综述·手术",doi:"10.1007/s00383-026-06445-z",pmid:"42043565"},
  ]},
  { name: "短肠综合征 short bowel syndrome (SBS)", items: [
    {pt:"全国性研究：慢性肠衰竭从儿童到成人的长期转归（长期家庭肠外营养）。",
     j:"Clin Nutr（JCR Q1）",d:"2026-04",t:"多中心·结局",doi:"10.1016/j.clnu.2026.106676",pmid:"42105609"},
    {pt:"替度鲁肽治疗第一年小儿 SBS 的生长轨迹（GLP-2 类似物疗效）。",
     j:"Clin Nutr（JCR Q1）",d:"2026-05",t:"队列·治疗",doi:"10.1016/j.clnu.2026.106702",pmid:"42275987"},
    {pt:"结肠节段反转术：用于部分 SBS 患儿的可选手术方式及其疗效。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-05",t:"手术",doi:"10.1016/j.jpedsurg.2026.163209",pmid:"42190869"},
    {pt:"回顾队列：回盲瓣保留可缩短小儿 SBS 的肠外营养时间并减少导管相关血流感染(CRBSI)。",
     j:"Pediatr Surg Int（JCR Q2）",d:"2026-05",t:"回顾队列·手术",doi:"10.1007/s00383-026-06413-7",pmid:"42118337"},
    {pt:"[基础·一笔带过] DREAM(机械辅助远端肠内容物再循环)在大动物模型中促进肠适应、改善肠衰竭相关肝病(IFALD)。",
     j:"Gastroenterology（JCR Q1）",d:"2026-06",t:"基础/转化",doi:"10.1053/j.gastro.2026.05.024",pmid:"42269947"},
  ]},
  { name: "先天性胆道扩张症与胆总管囊肿 choledochal cyst / biliary dilatation", items: [
    {pt:"迄今最大系列：腹腔镜/机器人胆总管囊肿切除中肝门异位胆管(ABD)的分类与重建策略(肝管十二指肠吻合、导管成形/双吻合)。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-02",t:"回顾队列·手术",doi:"10.1016/j.jpedsurg.2026.163018",pmid:"41708014"},
    {pt:"儿童胆总管囊肿切除术后长期随访：5 年后仍可发生晚期并发症，强调长期监测与过渡期管理。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-02",t:"回顾·预后",doi:"10.1016/j.jpedsurg.2026.162966",pmid:"41638356"},
    {pt:"深度学习(YOLOv12)在增强 CT 上自动识别先天性胆道扩张的腹侧右肝动脉变异，达高年资放射科医师水平，辅助术前评估。",
     j:"Pediatr Radiol（JCR Q2）",d:"2026-03",t:"诊断/AI",doi:"10.1007/s00247-026-06588-0",pmid:"41870581"},
    {pt:"前瞻队列(123 例)：小儿尿道镜 vs 软性胆道镜清除胆总管囊肿远端蛋白栓/结石——清除率均 100%，尿道镜效率更高、操作时间更短。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-05",t:"前瞻队列·手术",doi:"10.1016/j.jpedsurg.2026.163206",pmid:"42155889"},
  ]},
  { name: "肾母细胞瘤 Wilms tumor / nephroblastoma", items: [
    {pt:"英国复发 Wilms 瘤(UKW-R)临床试验结果：旨在改善复发后历史性偏低的生存率。",
     j:"Pediatr Blood Cancer（JCR Q2）",d:"2026-03",t:"临床试验·治疗",doi:"10.1002/1545-5017.70191",pmid:"41834439"},
    {pt:"ICG 荧光显像用于小儿肾肿瘤(Wilms)前哨淋巴结识别，探索标准化操作方案。",
     j:"Pediatr Surg Int（JCR Q2）",d:"2026-03",t:"多中心·手术",doi:"10.1007/s00383-026-06377-8",pmid:"41784812"},
    {pt:"SIOP-RTSG / UK-IMPORT 联合：Wilms 瘤伴骨转移(WT-BM)患者的临床特征与生存（罕见高危亚组）。",
     j:"Pediatr Blood Cancer（JCR Q2）",d:"2026-04",t:"多中心·预后",doi:"10.1002/1545-5017.70270",pmid:"42003563"},
    {pt:"英国/爱尔兰两项连续研究：Wilms 瘤方案依从性及其差异对结局的影响。",
     j:"Pediatr Blood Cancer（JCR Q2）",d:"2026-04",t:"多中心·质控",doi:"10.1002/1545-5017.70324",pmid:"41983613"},
    {pt:"[基础·一笔带过] 多中心：俄罗斯儿童 Wilms 瘤易感性的遗传与表观遗传驱动因素。",
     j:"Int J Mol Sci（JCR Q2）",d:"2026-05",t:"基础/遗传",doi:"10.3390/ijms27094066",pmid:"42123644"},
  ]},
  { name: "骶尾部畸胎瘤 sacrococcygeal teratoma (SCT)", items: [
    {pt:"“SCT-study”全球队列(62 国/132 中心/3388 例)：SCT 较 Currarino 综合征伴骶前畸胎瘤恶变率更高且随年龄增加；两组总生存相当。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-03",t:"多中心队列·预后",doi:"10.1016/j.jpedsurg.2025.162848",pmid:"42250912"},
    {pt:"骨盆内肿瘤高度(ITH)作为 SCT 术后长期排尿/排便功能结局的新预测指标，较肿瘤大小/Altman 分型更客观。",
     j:"Pediatr Blood Cancer（JCR Q2）",d:"2026-03",t:"回顾·预后",doi:"10.1002/1545-5017.70264",pmid:"41846383"},
    {pt:"新生儿 SCT 切除围术期结局与输血实践：输血率 59%、术后不良事件 39%；免疫型肿瘤、早产、瘤体大等为输血预测因素。",
     j:"Paediatr Anaesth（JCR Q2）",d:"2026-03",t:"回顾·围术期",doi:"10.1002/pan.70163",pmid:"41806167"},
    {pt:"Meta(21 研究/1399 例)：新生儿/婴儿 SCT 手术结局——病死约 5%、复发约 9%，伤口/排尿/排便功能障碍可观，强调切除尾骨与长期随访。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-04",t:"SR+MA·手术",doi:"10.1016/j.jpedsurg.2026.163160",pmid:"42061606"},
  ]},
  { name: "肝母细胞瘤 hepatoblastoma (HB)", items: [
    {pt:"成人“肝切除后肝衰竭(PHLF)”标准在小儿肝肿瘤手术中的局限性（成人容量规则不适用于儿童）。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-03",t:"回顾·手术",doi:"10.1016/j.jpedsurg.2026.163045",pmid:"41780588"},
    {pt:"SIOPEL 共识：PHITT 试验结束后肝母细胞瘤“放射-手术”决策的过渡期推荐（手术决策指导）。",
     j:"Semin Pediatr Surg（JCR Q2）",d:"2026-06",t:"共识·手术",doi:"10.1016/j.sempedsurg.2026.151664",pmid:"42276863"},
    {pt:"大样本单中心：高危肝母细胞瘤行肝移植(LTx)可获优良结局。",
     j:"Pediatr Transplant（JCR Q2）",d:"2026-06",t:"单中心·手术/移植",doi:"10.1111/petr.70354",pmid:"42220061"},
    {pt:"[基础·一笔带过] 巨噬细胞极化与空间结构刻画肝母细胞瘤免疫微环境并与预后相关。",
     j:"Am J Pathol（JCR Q1）",d:"2026-06",t:"基础/预后",doi:"10.1016/j.ajpath.2026.05.006",pmid:"42270070"},
  ]},
  { name: "婴儿血管瘤 infantile hemangioma (IH)", items: [
    {pt:"回顾(798 例)：气道型婴儿血管瘤的危险因素——“胡须区”节段型血管瘤风险最高(约 33%)，普萘洛尔多可控制。",
     j:"Acta Paediatr（JCR Q2）",d:"2026-03",t:"回顾·诊断",doi:"10.1111/apa.70513",pmid:"41860115"},
    {pt:"真实世界：1–5 岁持续性婴儿血管瘤局部噻吗洛尔治疗——1% 浓度对超过婴儿期者仍可获益。",
     j:"Dermatol Ther (Heidelb)（JCR Q2）",d:"2026-05",t:"回顾·治疗",doi:"10.1007/s13555-026-01782-2",pmid:"42189400"},
    {pt:"回顾(470 例)：口服普萘洛尔起始后婴儿血管瘤溃疡的发生率与危险因素（混合型/不定型/节段型为独立危险因素）。",
     j:"J Am Acad Dermatol（JCR Q1）",d:"2026-06",t:"回顾·治疗",doi:"10.1016/j.jaad.2026.06.005",pmid:"42250725"},
    {pt:"[基础·一笔带过] 端粒细胞(telocyte)分泌的 PTX3 经 FGF2-PTX3 阻断内皮 FGFR 信号、以血管修剪驱动血管瘤消退。",
     j:"PNAS（JCR Q1）",d:"2026-06",t:"基础",doi:"10.1073/pnas.2526271123",pmid:"42268878"},
  ]},
  { name: "加速康复外科 enhanced recovery after surgery (ERAS)", items: [
    {pt:"在青少年髋臼周围截骨术中实施 ERAS 路径的经验。",
     j:"Paediatr Anaesth（JCR Q2）",d:"2026-04",t:"实施研究",doi:"10.1002/pan.70196",pmid:"41999143"},
    {pt:"系统综述：小儿加速康复外科(ERAS)方案包含哪些要素及如何推动落地——首个系统梳理儿科 ERAS 内容的综述。",
     j:"J Am Coll Surg（JCR Q1）",d:"2026-06",t:"系统综述",doi:"10.1097/XCS.0000000000001923",pmid:"41848177"},
    {pt:"冷冻镇痛(cryoanalgesia)用于漏斗胸微创(Nuss)矫治的术后益处——三级中心结果（ERAS 相关镇痛）。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-06",t:"回顾·镇痛",doi:"10.1016/j.jpedsurg.2026.163244",pmid:"42288292"},
  ]},
  { name: "巨结肠相关小肠结肠炎 Hirschsprung-associated enterocolitis (HAEC)", items: [
    {pt:"ERNICA 2025 更新指南：直乙状结肠型先天性巨结肠的管理（含巨结肠相关小肠结肠炎 HAEC 防治）。",
     j:"J Pediatr Gastroenterol Nutr（JCR Q2）",d:"2026-04",t:"指南",doi:"10.1002/jpn3.70442",pmid:"42057764"},
    {pt:"PCPLC 分析：21三体(Trisomy 21)对巨结肠拖出术后小肠结肠炎(HAEC)及排便功能的影响。",
     j:"J Pediatr Surg（JCR Q2）",d:"2026-06",t:"多中心·结局",doi:"10.1016/j.jpedsurg.2026.163227",pmid:"42251887"},
  ]},
  { name: "自发性肠穿孔 spontaneous intestinal perforation (SIP)", items: [
    {pt:"自发性肠穿孔(SIP)的腹腔引流：单中心 20 年回顾。",
     j:"Pediatr Surg Int（JCR Q2）",d:"2026-05",t:"回顾·手术",doi:"10.1007/s00383-026-06446-y",pmid:"42168716"},
    {pt:"早产儿肠穿孔：腹腔引流 vs 一期剖腹的病因导向手术策略对比（回顾队列）。",
     j:"BMC Surg（JCR Q2）",d:"2026-06",t:"对比队列·手术",doi:"10.1186/s12893-026-03879-z",pmid:"42271313"},
  ]},
  { name: "便秘 constipation", items: [
    {pt:"Meta：小儿功能性便秘的非药物治疗的有效性与安全性。",
     j:"BMJ Paediatr Open（JCR Q2）",d:"2026-01",t:"SR+MA·治疗",doi:"10.1136/bmjpo-2025-004235",pmid:"41605533"},
    {pt:"Meta：物理治疗干预对儿童/青少年功能性便秘的疗效。",
     j:"Eur J Pediatr（JCR Q2）",d:"2026-04",t:"SR+MA·治疗",doi:"10.1007/s00431-026-06831-8",pmid:"41961325"},
    {pt:"前瞻多中心：儿童便秘排便管理评分工具(Pediatric Bowel Management Scoring Tool)的临床效用。",
     j:"Eur J Pediatr（JCR Q2）",d:"2026-04",t:"多中心·管理",doi:"10.1007/s00431-026-06901-x",pmid:"41944900"},
  ]},
  { name: "慢性假性肠梗阻 chronic intestinal pseudo-obstruction (CIPO)", items: [
    {pt:"巨膀胱-小结肠-肠蠕动不良综合征(MMIHS)新生儿期前后的影像表现图谱（CIPO 重要类型）。",
     j:"Pediatr Radiol（JCR Q2）",d:"2026-01",t:"影像综述·诊断",doi:"10.1007/s00247-026-06526-0",pmid:"41591435"},
    {pt:"[基础·一笔带过] 肠道菌群在慢性肠假性梗阻(CIPO)中的作用，并探讨粪菌移植(FMT)作为治疗选择。",
     j:"Gut Microbes（JCR Q1）",d:"2026-01",t:"基础/转化",doi:"10.1080/19490976.2025.2610597",pmid:"41503704"},
    {pt:"英国 BSPGHAN 调查：小儿肠假性梗阻(PIPO)的营养支持现状。",
     j:"Nutrients（JCR Q2）",d:"2026-05",t:"调查·营养",doi:"10.3390/nu18101575",pmid:"42197034"},
  ]},
  { name: "胰母细胞瘤 pancreatoblastoma (PBL)", items: [
    {pt:"单中心：放疗对胰母细胞瘤的局部控制效果及预后因素（罕见儿童肿瘤）。",
     j:"Pediatr Blood Cancer（JCR Q2）",d:"2026-01",t:"单中心·治疗",doi:"10.1002/1545-5017.70022",pmid:"41560590"},
    {pt:"儿童胰腺实性假乳头状瘤(SPN)与胰母细胞瘤的超声造影(CEUS)特征初探。",
     j:"Diagnostics（JCR Q2）",d:"2026-02",t:"诊断·影像",doi:"10.3390/diagnostics16030474",pmid:"41681792"},
  ]},
  { name: "胰腺实性假乳头状瘤 solid pseudopapillary tumor (SPT)", items: [
    {pt:"多机构：ABCD1 作为活检样本中胰腺实性假乳头状瘤(SPN)的高敏感诊断标志物。",
     j:"Hum Pathol（JCR Q2）",d:"2026-04",t:"多中心·诊断",doi:"10.1016/j.humpath.2026.106125",pmid:"42002112"},
    {pt:"综述：保留实质的胰腺手术(parenchyma-sparing)的现行指征、结果与前景（SPN 为主要适应证之一）。",
     j:"Cancers (Basel)（JCR Q2）",d:"2026-05",t:"综述·手术",doi:"10.3390/cancers18101550",pmid:"42192910"},
  ]},
  { name: "肛周脓肿 perianal abscess", items: [
    {pt:"多中心：儿童肛周脓肿与肛瘘患者发生克罗恩病的风险随年龄增加。",
     j:"J Pediatr Gastroenterol Nutr（JCR Q2）",d:"2026-02",t:"多中心·结局",doi:"10.1002/jpn3.70373",pmid:"41742643"},
    {pt:"病例对照：婴儿早期喂养方式与肛周脓肿发生风险。",
     j:"Pediatr Surg Int（JCR Q2）",d:"2026-03",t:"病例对照·病因",doi:"10.1007/s00383-026-06373-y",pmid:"41790252"},
    {pt:"手术治疗的儿童肛周脓肿：临床特征及其后续诊断克罗恩病的比例。",
     j:"Eur J Pediatr（JCR Q2）",d:"2026-04",t:"回顾·手术",doi:"10.1007/s00431-026-06950-2",pmid:"41964806"},
  ]},
  { name: "肛瘘 perianal fistula", items: [
    {pt:"年轻克罗恩病患者肛周瘘性并发症的抗生素使用模式（多为克罗恩相关肛瘘）。",
     j:"J Pediatr（JCR Q1）",d:"2026-05",t:"回顾·治疗",doi:"10.1016/j.jpeds.2026.115142",pmid:"42105935"},
  ]},
];

const BLUE="2E74B5", GREY="7F7F7F";
const border={style:BorderStyle.SINGLE,size:1,color:"BFBFBF"};
const borders={top:border,bottom:border,left:border,right:border,insideHorizontal:border,insideVertical:border};
const m={top:60,bottom:60,left:100,right:100};
const COLW=[1500,4600,2500,1300];

function cell(w,children,fill){return new TableCell({width:{size:w,type:WidthType.DXA},margins:m,
  shading:fill?{fill,type:ShadingType.CLEAR,color:"auto"}:undefined,children});}
function headerRow(){
  const h=["添加/不添加","文献要点（据 PubMed，自撰总结）","期刊（JCR 分区）· 年月 · 类型","DOI"];
  return new TableRow({tableHeader:true,children:h.map((c,i)=>cell(COLW[i],
    [new Paragraph({children:[new TextRun({text:c,bold:true,color:"FFFFFF",size:18})]})],BLUE))});
}
function entryRow(e){
  const basic=e.pt.indexOf("[基础")===0;
  const fill=basic?"FBF3E2":undefined;
  return new TableRow({children:[
    cell(COLW[0],[new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"☐ 添加  ☐ 不添加",size:16,color:GREY})]})],fill),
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

function buildMonth(ym){           // ym = "2026-05"
  const mnum = parseInt(ym.split('-')[1],10);
  const groups = data.map(d=>({name:d.name, items:d.items.filter(e=>e.d===ym)})).filter(g=>g.items.length>0);
  const total = groups.reduce((s,g)=>s+g.items.length,0);
  if(total===0){ console.log("(skip, 0 entries):", ym); return; }

  const children=[];
  children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:80},
    children:[new TextRun({text:`小儿外科文献进展更新 · 2026年${mnum}月（新增病种）`,bold:true,size:32,color:BLUE})]}));
  children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:40},
    children:[new TextRun({text:`检索范围 2026年${mnum}月（发表日期）｜来源 PubMed｜JCR Q1+Q2、排除 Case Report 与政策性、重临床`,size:18,color:GREY})]}));
  children.push(new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:180},
    children:[new TextRun({text:`本月共 ${total} 条 · 一个自然月一份文件`,italics:true,size:18,color:GREY})]}));

  const notes=[
    "以下文献据 PubMed 检索所得，每条附 DOI 链接；要点为自撰精简总结，非原文摘要。",
    "纳入 JCR Q1+Q2（Q1 加粗、Q2 普通字体）；已排除 Case Report、政策性/卫生服务类。重临床（手术/诊断/指南），病因/基础每病≤1 条（浅黄底）。",
    "仅纳入显示发表日期落在本月的文献；某些病本月无命中则不列出。JCR 分区为模型尽力判定，仅供核对。",
    "请在每条“添加/不添加”栏勾选；保存后告诉我，我只把标“添加”的条目写入原文件对应疾病标题下。",
  ];
  notes.forEach(n=>children.push(new Paragraph({spacing:{after:60},children:[new TextRun({text:"• "+n,size:18})]})));
  children.push(new Paragraph({spacing:{after:120},children:[new TextRun("")]}));

  groups.forEach(dis=>{
    children.push(new Paragraph({heading:HeadingLevel.HEADING_2,spacing:{before:160,after:80},
      children:[new TextRun({text:dis.name,bold:true,size:24,color:BLUE})]}));
    const rows=[headerRow()]; dis.items.forEach(e=>rows.push(entryRow(e)));
    children.push(new Table({width:{size:9900,type:WidthType.DXA},columnWidths:COLW,borders,rows}));
  });
  children.push(new Paragraph({spacing:{before:240},
    children:[new TextRun({text:"数据来源：PubMed (https://pubmed.ncbi.nlm.nih.gov/)。每篇 DOI 链接见上表。",size:16,color:GREY})]}));

  const doc=new Document({styles:{default:{document:{run:{font:"Arial",size:18}}}},
    sections:[{properties:{page:{size:{width:12240,height:15840},margin:{top:1080,right:1080,bottom:1080,left:1080}}},children}]});
  const out = path.join(BASE, `文献进展更新 2026.${mnum}.docx`);
  return Packer.toBuffer(doc).then(b=>{fs.writeFileSync(out,b);console.log("written:",out,total,"entries",b.length,"bytes");});
}

const months = process.argv.slice(2);
if(months.length===0){ console.log("usage: node build_digest_monthly.js 2026-02 2026-03 ..."); process.exit(1); }
(async()=>{ for(const ym of months) await buildMonth(ym); })();
