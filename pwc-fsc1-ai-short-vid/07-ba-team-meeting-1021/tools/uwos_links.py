import sys, copy
exec(open(sys.argv[3], encoding='utf8').read())
from pptx.dml.color import RGBColor
src, out = sys.argv[1], sys.argv[2]
p = Presentation(src)
MCK = "https://www.mckinsey.com/industries/financial-services/our-insights/insurance-blog/the-future-underwriting-operating-system-from-inbox-to-ai-nerve-center"
BLK = "https://www.blackrock.com/gls-download/literature/presentation/global-insurance-report.pdf"

def linked_para(sh, parts):
    """parts: list of (text, url_or_None); rebuild first paragraph as several runs, keep first run's format."""
    tf = sh.text_frame
    set_tf(tf, [(0, parts[0][0])])
    para = tf.paragraphs[0]
    proto = para.runs[0]._r
    for text_, url in parts[1:]:
        r = copy.deepcopy(proto); proto.getparent().append(r) if False else None
        para._p.insert(list(para._p).index(para.runs[-1]._r) + 1, r)
        para.runs[-1].text = text_
    for run, (text_, url) in zip(para.runs, parts):
        if url:
            run.hyperlink.address = url
            run.font.underline = True

# ---------------- slide 3
s = p.slides[2]
st(s, 6, "McKinsey UWOS：核保轉向「AI 代理優先、人類做最終判斷」")
st(s, 19, "模組化")
st(s, 20, "依案件動態分派")
st(s, 10, "核心自做、其餘靠夥伴", "可以一塊一塊替換", "每家的組合都不一樣")
st(s, 39, "AI 代理：承擔大部分處理工作")
linked_para(find(s, 12), [("FSC1 BA 組會｜文章分享（資料來源：", None), ("McKinsey & Company, 2026", MCK), ("；", None),
                          ("BlackRock 2026 Global Insurance Report", BLK), ("）", None)])
# banner source line clickable too
b = find(s, 17)
b.click_action.hyperlink.address = BLK

# ---------------- slide 4
s = p.slides[3]
st(s, 49, "McKinsey 建議不要等整個企業資料模型完美才開始，而是從高案件量、資料齊全的流程切入，先定好控制機制，再擴大到更多領域。先行動的保險公司，將主導未來十年的速度、服務與核保紀律。")
st(s, 1077, "重點")
st(s, 1078, "啟發")
set_tf(find(s, 1076).text_frame, [(0, "UWOS 不是多加一個工具，而是重新分配人與 AI Agent 的工作：例行交給系統，判斷留給人。"), (0, "原文拆成 6 大領域、45 項能力，由一個智慧層串起。")])
st(s, 51, "UWOS：AI 先做、人來判斷")
# readability: bottom bars from white italic on orange to dark text on light fill, with a lead-in label
labels = ["做法 1｜", "做法 2｜", "做法 3｜"]
texts = ["寫需求時，標出每一步是「系統自動」、「AI 輔助＋人確認」或「人判斷」", "AI 產出要可追溯：保留依據與前例，人工 review 才有基礎", "先挑一個高件量、資料齊全的流程試做，驗證後再擴大"]
for sid, lab, t in zip((1094, 1095, 1096), labels, texts):
    sh = find(s, sid)
    st(s, sid, lab + t)
    sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(PALE)
    sh.line.color.rgb = RGBColor.from_string(LIGHT); sh.line.width = Pt(0.75)
    for para in sh.text_frame.paragraphs:
        for r in para.runs:
            r.font.italic = False; r.font.bold = True; r.font.color.rgb = RGBColor.from_string(TEXT)
linked_para(find(s, 2), [("FSC1 BA 組會｜McKinsey UWOS 文章分享（資料來源：", None), ("McKinsey & Company, 2026", MCK), ("）", None)])

for sl in p.slides:
    for e in [e for e in sl._element.iter(qn('p:extLst')) if len(e) == 0]:
        e.getparent().remove(e)
p.save(out)
print("saved")
