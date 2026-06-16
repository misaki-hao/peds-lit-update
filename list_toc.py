# -*- coding: utf-8 -*-
# 抽取 NOTES 目录版.docx 中全部 TC 目录条目标签（中英文双语标签）
import re, sys, zipfile, os
sys.stdout.reconfigure(encoding='utf-8')
# 默认指向脚本上一级目录（即“NOTE 工作流/”），可用环境变量 PEDS_NOTE_DIR 覆盖
BASE = os.environ.get("PEDS_NOTE_DIR") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOC = os.path.join(BASE, "NOTES 目录版.docx")

with zipfile.ZipFile(DOC) as z:
    xml = z.read('word/document.xml').decode('utf-8')

# 按文档顺序拼接所有 instrText，再抓 TC "..." 标签
instr = ''.join(re.findall(r'<w:instrText[^>]*>(.*?)</w:instrText>', xml, re.S))
def unesc(s):
    return (s.replace('&amp;','&').replace('&lt;','<').replace('&gt;','>')
             .replace('&quot;','"').replace('&apos;',"'"))
labels = [unesc(m.group(1)).strip() for m in re.finditer(r'TC\s+&quot;(.*?)&quot;', instr, re.S)]
# 兼容未转义引号的情况
if not labels:
    labels = [m.group(1).strip() for m in re.finditer(r'TC\s+"(.*?)"', instr, re.S)]

print("TC 条目总数:", len(labels))
for i, lb in enumerate(labels, 1):
    print(f"{i:>3}. {lb}")
