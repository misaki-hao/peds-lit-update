# -*- coding: utf-8 -*-
# 新写回：把文献按“病因/诊断/治疗/预后”等小节，分散插入对应疾病节内；并移除旧的【文献进展】整块。
# 默认 DRY RUN（只打印放置预览）；加 --write 才改文件。
import re, sys, zipfile, os
sys.stdout.reconfigure(encoding='utf-8')
WRITE = ('--write' in sys.argv)
BASE = os.environ.get("PEDS_NOTE_DIR") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOC = os.path.join(BASE, "NOTES 目录版.docx")
UPD = "2026-06-16"   # 本次更新日期

# 每条：(类别, 1-2句总结, 期刊(分区), 发表年月日, DOI)
DISEASES = [
 ("胆道闭锁 biliary atresia", [
   ("诊断","基于超声图像的 AI 模型诊断胆道闭锁，灵敏度约 93.8%、特异度约 93.2%（AUC 0.94），可作辅助诊断工具。","Eur J Radiol(Q1)","2026-01-02","10.1016/j.ejrad.2025.112651"),
   ("治疗","单臂 II 期试验(n=10，成人自体肝存活者)：贝扎贝特口服 12 周显著降低 ALP 等胆汁淤积指标，或为延缓肝移植的选择。","Hepatol Commun(Q1)","2026-01-05","10.1097/HC9.0000000000000877"),
   ("预后","196 例回顾：囊性胆道闭锁(III型变异)较非囊性预后更好，支持按亚型进行预后分层。","Surg Endosc(Q1)","2026-01-23","10.1007/s00464-026-12583-1"),
   ("预后","系统综述+Meta(30 研究/4399 例)：Kasai 术后总胆红素、ALT、GGT 可预测自体肝存活；MMP-7、总胆汁酸价值待验证。","J Pediatr Gastroenterol Nutr(Q2)","2026-01-29","10.1002/jpn3.70355"),
   ("病因","[基础] FDX1 介导的“铜死亡”在牛磺胆酸促铜蓄积下加重胆汁淤积性肝损伤，为发病机制提供新视角。","Cell Death Discov(Q2)","2026-01-09","10.1038/s41420-025-02861-7"),
 ]),
 ("先天性巨结肠 Hirschsprung", [
   ("诊断","可行性研究：荧光共聚焦显微镜用于术中/病理诊断，可快速判断有无神经节细胞。","J Pediatr Surg(Q2)","2026-01-30","10.1016/j.jpedsurg.2026.162973"),
   ("治疗","高量中心：全结肠型巨结肠行 Swenson 回肠肛管拖出术的早期功能结局，为术式选择补充证据。","J Pediatr Surg(Q2)","2026-01-27","10.1016/j.jpedsurg.2026.162947"),
   ("治疗","比较研究：经肛 Swenson 式 vs 直肠内拖出术对巨结肠相关小肠结肠炎(HAEC)风险的影响。","PLoS One(Q2)","2026-01-08","10.1371/journal.pone.0340813"),
   ("病因","[基础] Xq28 区变异是巨结肠的男性特异易感因素，为遗传机制与性别差异提供线索。","J Surg Res(Q2)","2026-01-13","10.1016/j.jss.2025.12.017"),
 ]),
 ("肠闭锁 intestinal atresia", [
   ("病因","芬兰登记(1987–2019)：肠闭锁患病率、合并畸形与生存(空回肠 88%、结肠 94%)；母亲胰岛素及丙酸衍生物用药或增加风险。","Acta Paediatr(Q2)","2026-01-14","10.1111/apa.70450"),
   ("治疗","意大利三学会联合立场文件：新生儿胃肠道大手术(含肠闭锁)的围手术期营养管理建议。","Ital J Pediatr(Q2)","2026-01-10","10.1186/s13052-025-02188-0"),
 ]),
 ("神经母细胞瘤 neuroblastoma", [
   ("治疗","综述：高危神经母细胞瘤首次复发的现行治疗策略(复发后系统/局部治疗、靶向与免疫)。","Eur J Cancer(Q1)","2026-01-29","10.1016/j.ejca.2026.116254"),
   ("预后","INRG 更新报告：免疫治疗时代后较大儿童/青少年(AYA)神经母细胞瘤的预后改善。","Pediatr Blood Cancer(Q2)","2026-01-16","10.1002/1545-5017.70124"),
   ("预后","多中心：常规 MRI 肿瘤血供分形维数与高危 NB 化疗反应及无事件生存相关，可作影像预后标志。","Radiol Imaging Cancer(Q2)","2026-01","10.1148/rycan.250070"),
   ("治疗","离体药物敏感性检测补充分子谱用于儿童精准肿瘤学(含高危颅外实体瘤)，为功能性精准用药提供依据。","NPJ Precis Oncol(Q1)","2026-01-10","10.1038/s41698-025-01266-0"),
   ("病因","[基础] YAP1 增强人肾上腺素能型 NB 细胞的间充质型基因表达，参与表型可塑性/耐药。","Cancers(Q2)","2026-01-26","10.3390/cancers18030383"),
 ]),
 ("肛门直肠畸形 anorectal malformation", [
   ("治疗","肠道管理项目(98 例)：约半数 2 年内由灌肠降级为口服泻药(ARM 占比小)，为排便管理与降级时机提供参考。","J Pediatr Surg(Q2)","2026-01-29","10.1016/j.jpedsurg.2026.162952"),
 ]),
]

# 类别 -> 该病实际小节标签关键词（按优先级取第一个存在的）
CAT = {
 "病因": ["病因","发病机制","病理生理","病理类型","病理"],
 "诊断": ["诊断","影像学检查","影像","实验室检查","辅助检查"],
 "治疗": ["治疗","手术治疗","手术","治疗原则"],
 "预后": ["预后和疗效","预后","随访"],
}

xml = zipfile.ZipFile(DOC).read('word/document.xml').decode('utf-8')
spans = [(m.start(), m.end()) for m in re.finditer(r'<w:p\b.*?</w:p>', xml, re.S)]
def seg(i): return xml[spans[i][0]:spans[i][1]]
def clean(i):
    s = seg(i); s = re.sub(r'<w:tab\b[^>]*/>',' ',s)
    return re.sub(r'\s+',' ',''.join(re.findall(r'<w:t[^>]*>(.*?)</w:t>',s,re.S))).strip()
texts = [clean(i) for i in range(len(spans))]
def centered(i): return 'w:jc w:val="center"' in seg(i)
def bilingual(t): return len(t) < 100 and bool(re.search(r'[一-鿿]',t)) and bool(re.search(r'[A-Za-z]',t))
heads = [i for i in range(len(spans)) if centered(i) and bilingual(texts[i])]

def section(prefix):
    h = next((i for i in heads if texts[i].startswith(prefix)), None)
    if h is None: return None
    nxt = next((i for i in heads if i > h), len(spans))
    return (h, nxt)

def is_label(t):
    if not t or len(t) > 22: return False
    core = t.lstrip('*＊ ').rstrip('：: ').strip()
    return len(core) <= 14 and (t.startswith('*') or t.startswith('＊') or t.endswith('：') or t.endswith(':'))
def core_of(t): return t.lstrip('*＊ ').rstrip('：: ').strip()

def find_sub(h, nxt, cat):
    for kw in CAT[cat]:
        for i in range(h+1, nxt):
            if is_label(texts[i]) and core_of(texts[i]).startswith(kw):
                return i, texts[i]
    return None, None

def esc(s): return s.replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')
def line_xml(cat, summ, j, date, doi):
    txt = "▸【文献进展·%s更新】%s（%s，发表 %s）DOI: https://doi.org/%s" % (UPD, summ, j, date, doi)
    return ('<w:p><w:pPr><w:ind w:left="420" w:hanging="200"/><w:spacing w:before="20" w:after="20"/></w:pPr>'
            '<w:r><w:rPr><w:color w:val="1F6E43"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:p>') % esc(txt)

# 1) 计划：把每条放到哪个小节；2) 找出要删除的旧【文献进展】块
ops = []     # (pos, kind, payload)  kind: 'ins' or 'del'(payload=end)
plan = []
for prefix, items in DISEASES:
    sec = section(prefix)
    if not sec:
        plan.append((prefix, "！未找到疾病节", "", "")); continue
    h, nxt = sec
    for cat, summ, j, date, doi in items:
        li, lt = find_sub(h, nxt, cat)
        if li is None:
            # 兜底：插到标题段之后
            pos = spans[h][1]; where = "（无对应小节→标题下）"
        else:
            pos = spans[li][1]; where = f"小节[{li}] {lt}"
        ops.append((pos, 'ins', line_xml(cat, summ, j, date, doi)))
        plan.append((prefix, f"{cat} → {where}", date, summ[:34]))

# 旧块删除：标题段后紧跟的【文献进展…】段 + 其后所有以 • 开头的段
del_count = 0
for prefix, _ in DISEASES:
    sec = section(prefix)
    if not sec: continue
    h, nxt = sec
    i = h+1
    while i < nxt:
        if texts[i].startswith("【文献进展"):
            j = i
            while j < nxt and (texts[j].startswith("【文献进展") or texts[j].startswith("•")):
                ops.append((spans[j][0], 'del', spans[j][1])); del_count += 1; j += 1
            i = j
        else:
            i += 1

print("== 放置预览（DRY RUN）==" if not WRITE else "== 写入中 ==")
for prefix, where, date, summ in plan:
    print(f"[{prefix.split()[0]}] {where}")
    print(f"    ▸{summ}…（发表 {date}）")
print(f"\n新增条目: {len([o for o in ops if o[1]=='ins'])}  待删除旧块段落: {del_count}")

if WRITE:
    # 统一成 (start,end,flag,repl)，按 start 升序、同位置插入优先于删除；单次游标重建（全部基于原始偏移），避免偏移冲突
    edits = []
    for pos, kind, payload in ops:
        if kind == 'ins': edits.append((pos, pos, 0, payload))   # 零宽插入
        else: edits.append((pos, payload, 1, ""))                # payload 此处是删除段的结束偏移
    edits.sort(key=lambda e: (e[0], e[2]))
    out = []; cur = 0
    for start, end, _flag, repl in edits:
        if start < cur:   # 理论上不应发生（仅同点插入会 start==cur）
            continue
        out.append(xml[cur:start]); out.append(repl); cur = max(cur, end)
    out.append(xml[cur:])
    xml = ''.join(out)
    import xml.etree.ElementTree as ET
    ET.fromstring(xml)
    tmp = DOC + ".tmp"
    with zipfile.ZipFile(DOC,'r') as zin, zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            zout.writestr(it, xml.encode('utf-8') if it.filename=='word/document.xml' else zin.read(it.filename))
    try:
        os.replace(tmp, DOC); print("written:", DOC)
    except PermissionError:
        alt = os.path.join(BASE, "NOTES 目录版 (按小节).docx")
        os.replace(tmp, alt); print("原文件被占用 -> 另存:", alt)
else:
    print("（未写入。确认预览无误后加 --write）")
