# -*- coding: utf-8 -*-
# 按小节写回：把文献按“病因/诊断/治疗/预后”等小节分散插入对应疾病节内。
# 行格式：▸【文献进展·UPD更新】简略方法：研究结论（期刊，JCR Q?）DOI:...   —— 无发表日期；分区据官方 JCR 表。
# 重跑时会先删除本节内既有的 ▸ 行与旧【文献进展】整块，再用新文本替换，避免重复。
# 默认 DRY RUN；加 --write 才改文件（先校验 XML 良构再替换）。
import re, sys, zipfile, os
sys.stdout.reconfigure(encoding='utf-8')
WRITE = ('--write' in sys.argv)
BASE = os.environ.get("PEDS_NOTE_DIR") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOC = os.path.join(BASE, "NOTES 目录版.docx")
UPD = "2026-06-16"   # 本次更新日期

# 每条：(类别, 简略方法+研究结论, 期刊, JCR分区, DOI)。分区取自官方“2025JCRIF-分区”表(2024 JIF)。
DISEASES = [
 ("胆道闭锁 biliary atresia", [
   ("诊断","系统综述+Meta(9研究/11006例)：基于影像的 AI 识别胆道闭锁灵敏度约93.8%、特异度约93.2%(AUC0.94)，准确度优于传统影像，可作辅助诊断。","Eur J Radiol","Q1","10.1016/j.ejrad.2025.112651"),
   ("治疗","前瞻 II 期试验(n=10，自体肝存活成人)：贝扎贝特口服显著降低 ALP 等胆汁淤积指标，提示可减轻胆汁淤积、或延缓肝移植。","Hepatol Commun","Q1","10.1097/HC9.0000000000000877"),
   ("预后","回顾性分析(196例 III型 BA)：囊性 BA 预后优于非囊性，支持按亚型进行预后分层。","Surg Endosc","Q1","10.1007/s00464-026-12583-1"),
   ("预后","系统综述+Meta(30研究/4399例)：总胆红素、ALT、GGT 可预测 Kasai 术后自体肝存活，MMP-7 与总胆汁酸价值待验证。","J Pediatr Gastroenterol Nutr","Q1","10.1002/jpn3.70355"),
   ("病因","[基础] FDX1 介导的“铜死亡”在牛磺胆酸促铜蓄积下加重胆汁淤积性肝损伤，为发病机制提供新视角。","Cell Death Discov","Q1","10.1038/s41420-025-02861-7"),
 ]),
 ("先天性巨结肠 Hirschsprung", [
   ("诊断","可行性研究：荧光共聚焦显微镜可快速判断肠壁有无神经节细胞，为巨结肠术中/病理诊断提供新手段。","J Pediatr Surg","Q1","10.1016/j.jpedsurg.2026.162973"),
   ("治疗","单中心回顾(高量转诊中心)：报告全结肠型巨结肠 Swenson 回肠肛管拖出术的早期功能结局，为该型术式选择补充证据。","J Pediatr Surg","Q1","10.1016/j.jpedsurg.2026.162947"),
   ("治疗","比较研究：评估经肛 Swenson 式 vs 直肠内拖出术对巨结肠相关小肠结肠炎(HAEC)风险的影响。","PLoS One","Q2","10.1371/journal.pone.0340813"),
   ("病因","[基础] 遗传研究：Xq28 区变异是巨结肠的男性特异易感因素，或可解释短段型的男性高发。","J Surg Res","Q2","10.1016/j.jss.2025.12.017"),
 ]),
 ("肠闭锁 intestinal atresia", [
   ("病因","芬兰全国登记(1987–2019)：报告肠闭锁患病率/合并畸形/生存(空回肠88%、结肠94%)；母亲胰岛素及丙酸衍生物用药或为危险因素。","Acta Paediatr","Q2","10.1111/apa.70450"),
   ("治疗","意大利三学会联合立场文件：给出新生儿胃肠道大手术(含肠闭锁)围术期营养管理建议，强调避免长期禁食、及时合理营养支持。","Ital J Pediatr","Q1","10.1186/s13052-025-02188-0"),
 ]),
 ("神经母细胞瘤 neuroblastoma", [
   ("治疗","综述：高危神经母细胞瘤(>50%会复发)首次复发的治疗策略(系统/局部、靶向与免疫)；复发后4年总生存约20%，部分仍可长期存活。","Eur J Cancer","Q1","10.1016/j.ejca.2026.116254"),
   ("预后","INRG 多中心数据更新：免疫治疗时代后较大儿童/青少年及青年(AYA)神经母细胞瘤生存改善，并探讨区分预后的年龄切点。","Pediatr Blood Cancer","Q2","10.1002/1545-5017.70124"),
   ("预后","多中心：常规 MRI 肿瘤血供分形维数与高危 NB 化疗反应及无事件生存相关，可作影像预后标志物。","Radiol Imaging Cancer","Q1","10.1148/rycan.250070"),
   ("治疗","转化研究：离体(ex vivo)药敏筛选可补充分子谱，为儿童高危颅外实体瘤(含 NB)复发时精准用药提供快速依据。","NPJ Precis Oncol","Q1","10.1038/s41698-025-01266-0"),
   ("病因","[基础] YAP1 增强肾上腺素能型 NB 细胞的间充质型基因表达，参与表型可塑性与复发相关耐药。","Cancers","Q2","10.3390/cancers18030383"),
 ]),
 ("肛门直肠畸形 anorectal malformation", [
   ("治疗","回顾性研究(肠道管理项目)：约半数患儿可在随访中由灌肠降级为口服泻药，并识别成功降级的预测因素(队列中 ARM 占比小)。","J Pediatr Surg","Q1","10.1016/j.jpedsurg.2026.162952"),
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
def line_xml(summ, j, q, doi):
    txt = "▸【文献进展·%s更新】%s（%s，JCR %s）DOI: https://doi.org/%s" % (UPD, summ, j, q, doi)
    return ('<w:p><w:pPr><w:ind w:left="420" w:hanging="200"/><w:spacing w:before="20" w:after="20"/></w:pPr>'
            '<w:r><w:rPr><w:color w:val="1F6E43"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:p>') % esc(txt)

ops = []     # (pos, kind, payload)  kind: 'ins' / 'del'(payload=end)
plan = []
for prefix, items in DISEASES:
    sec = section(prefix)
    if not sec:
        plan.append((prefix, "！未找到疾病节", "")); continue
    h, nxt = sec
    # 先登记：删除本节内既有的 ▸ 行与旧【文献进展】整块/•
    for i in range(h+1, nxt):
        t = texts[i]
        if t.startswith("▸") or t.startswith("【文献进展") or t.startswith("•"):
            ops.append((spans[i][0], 'del', spans[i][1]))
    # 再登记：新行插入到对应小节
    for cat, summ, j, q, doi in items:
        li, lt = find_sub(h, nxt, cat)
        if li is None:
            pos = spans[h][1]; where = "（无对应小节→标题下）"
        else:
            pos = spans[li][1]; where = f"小节[{li}] {lt}"
        ops.append((pos, 'ins', line_xml(summ, j, q, doi)))
        plan.append((prefix, f"{cat} → {where}", f"{summ[:30]}…（{j}，JCR {q}）"))

print("== 放置预览（DRY RUN）==" if not WRITE else "== 写入中 ==")
for prefix, where, txt in plan:
    print(f"[{prefix.split()[0]}] {where}\n    ▸{txt}")
ndel = len([o for o in ops if o[1]=='del'])
print(f"\n新增条目: {len([o for o in ops if o[1]=='ins'])}  待删除(旧▸行/旧块)段落: {ndel}")

if WRITE:
    edits = []
    for pos, kind, payload in ops:
        if kind == 'ins': edits.append((pos, pos, 0, payload))
        else: edits.append((pos, payload, 1, ""))
    edits.sort(key=lambda e: (e[0], e[2]))
    out = []; cur = 0
    for start, end, _flag, repl in edits:
        if start < cur: continue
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
