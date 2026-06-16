# -*- coding: utf-8 -*-
import re, sys, zipfile, os
sys.stdout.reconfigure(encoding='utf-8')
WRITE = ('--write' in sys.argv)
# 默认指向脚本上一级目录（即“NOTE 工作流/”），可用环境变量 PEDS_NOTE_DIR 覆盖
BASE = os.environ.get("PEDS_NOTE_DIR") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOC = os.path.join(BASE, "NOTES 目录版.docx")
WORK = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_wb")

MONTH_TITLE = "【文献进展 · 2026年1月】（据 PubMed）"

DISEASES = [
  ("胆道闭锁 biliary atresia", [
    ("AI 超声诊断 BA：Meta(9 研究/11006 例)灵敏度~93.8%、特异度~93.2%(AUC 0.94)，可作辅助诊断。","Eur J Radiol(Q1)","2026-01","10.1016/j.ejrad.2025.112651"),
    ("贝扎贝特 II 期试验(成人自体肝存活者,n=10)：口服 12 周显著降低 ALP 等胆汁淤积指标，或延缓肝移植。","Hepatol Commun(Q1)","2026-01","10.1097/HC9.0000000000000877"),
    ("196 例：囊性 BA(III型变异)较非囊性预后更好，支持按亚型分层。","Surg Endosc(Q1)","2026-01","10.1007/s00464-026-12583-1"),
    ("Meta(30 研究/4399 例)：Kasai 术后总胆红素、ALT、GGT 可预测自体肝存活；MMP-7、总胆汁酸待验证。","J Pediatr Gastroenterol Nutr(Q2)","2026-01","10.1002/jpn3.70355"),
    ("[基础] FDX1 介导“铜死亡”在牛磺胆酸促铜蓄积下加重胆汁淤积性肝损伤。","Cell Death Discov(Q2)","2026-01","10.1038/s41420-025-02861-7"),
  ]),
  ("先天性巨结肠 Hirschsprung", [
    ("荧光共聚焦显微镜用于 HD 诊断(快速判断神经节细胞)，提供术中诊断新手段。","J Pediatr Surg(Q2)","2026-01","10.1016/j.jpedsurg.2026.162973"),
    ("高量中心：全结肠型 HD 行 Swenson 回肠肛管拖出术的早期功能结局。","J Pediatr Surg(Q2)","2026-01","10.1016/j.jpedsurg.2026.162947"),
    ("比较：经肛 Swenson 式 vs 直肠内拖出术对 HAEC 风险的影响。","PLoS One(Q2)","2026-01","10.1371/journal.pone.0340813"),
    ("[基础] Xq28 区变异为 HD 男性特异易感因素。","J Surg Res(Q2)","2026-01","10.1016/j.jss.2025.12.017"),
  ]),
  ("肠闭锁 intestinal atresia", [
    ("芬兰登记(1987–2019)：患病率、合并畸形与生存(空回肠 88%、结肠 94%)；母亲胰岛素及丙酸衍生物或增风险。","Acta Paediatr(Q2)","2026-01","10.1111/apa.70450"),
    ("意大利三学会联合立场文件：新生儿胃肠大手术(含肠闭锁)围术期营养管理建议。","Ital J Pediatr(Q2)","2026-01","10.1186/s13052-025-02188-0"),
  ]),
  ("神经母细胞瘤 neuroblastoma", [
    ("综述：高危 NB 首次复发的现行治疗策略(系统/局部、靶向与免疫)。","Eur J Cancer(Q1)","2026-01","10.1016/j.ejca.2026.116254"),
    ("INRG 更新报告：免疫治疗时代后较大儿童/AYA NB 预后改善。","Pediatr Blood Cancer(Q2)","2026-01","10.1002/1545-5017.70124"),
    ("多中心：MRI 肿瘤血供分形维数与高危 NB 化疗反应及无事件生存相关，可作影像预后标志。","Radiol Imaging Cancer(Q2)","2026-01","10.1148/rycan.250070"),
    ("离体药敏检测补充分子谱用于儿童精准肿瘤学(含高危颅外实体瘤)。","NPJ Precis Oncol(Q1)","2026-01","10.1038/s41698-025-01266-0"),
    ("[基础] YAP1 增强肾上腺素能型 NB 细胞的间充质型基因表达,参与表型可塑性/耐药。","Cancers(Q2)","2026-01","10.3390/cancers18030383"),
  ]),
  ("肛门直肠畸形 anorectal malformation", [
    ("肠道管理项目(98 例;功能性便秘 74%/HD 16%/ARM 7%)：约半数 2 年内由灌肠降级为口服泻药(ARM 占比小)。","J Pediatr Surg(Q2)","2026-01","10.1016/j.jpedsurg.2026.162952"),
  ]),
]

def esc(s): return s.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')

def block_xml(entries):
    out = ('<w:p><w:pPr><w:spacing w:before="120" w:after="40"/></w:pPr>'
           '<w:r><w:rPr><w:b/><w:color w:val="2E74B5"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
           '<w:t xml:space="preserve">%s</w:t></w:r></w:p>') % esc(MONTH_TITLE)
    for pt,j,d,doi in entries:
        line = '%s（%s，%s）DOI: https://doi.org/%s' % (pt, j, d, doi)
        out += ('<w:p><w:pPr><w:ind w:left="420" w:hanging="220"/><w:spacing w:after="20"/></w:pPr>'
                '<w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>'
                '<w:t xml:space="preserve">%s</w:t></w:r></w:p>') % esc('• '+line)
    return out

# unpack only document.xml
os.makedirs(os.path.join(WORK, "word"), exist_ok=True)
with zipfile.ZipFile(DOC) as z:
    xml = z.read('word/document.xml').decode('utf-8')

spans = [(m.start(), m.end()) for m in re.finditer(r'<w:p\b.*?</w:p>', xml, re.S)]
def clean(s,e):
    seg = xml[s:e]; seg = re.sub(r'<w:tab\b[^>]*/>',' ',seg)
    return re.sub(r'\s+',' ',''.join(re.findall(r'<w:t[^>]*>(.*?)</w:t>',seg,re.S))).strip()

inserts = []
for prefix, entries in DISEASES:
    hit = None
    for s,e in spans:
        t = clean(s,e)
        if t.startswith(prefix):
            hit = (s,e,t); break
    if not hit:
        # fallback: contains
        for s,e in spans:
            t = clean(s,e)
            if prefix in t and len(t) < 90:
                hit = (s,e,t); break
    assert hit, "未找到标题: "+prefix
    s,e,t = hit
    print(f"[{prefix}] -> 段落文本: {t[:60]}")
    inserts.append((e, block_xml(entries)))

if WRITE:
    inserts.sort(key=lambda x:x[0], reverse=True)
    for pos, blk in inserts:
        xml = xml[:pos] + blk + xml[pos:]
    import xml.etree.ElementTree as ET
    ET.fromstring(xml)  # well-formed check
    tmp = DOC + ".tmp"
    with zipfile.ZipFile(DOC,'r') as zin, zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            zout.writestr(it, xml.encode('utf-8') if it.filename=='word/document.xml' else zin.read(it.filename))
    try:
        os.replace(tmp, DOC); print("written:", DOC)
    except PermissionError:
        alt = os.path.join(BASE, "NOTES 目录版 (含文献进展).docx")
        os.replace(tmp, alt); print("原文件被占用 -> 另存:", alt)
else:
    print("DRY RUN（未写入）。确认无误后加 --write。")
