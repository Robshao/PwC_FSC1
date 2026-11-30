"""Three-slide McKinsey UWOS article share, built from the ghost deck (ghost-deck-uwos-3pages.md)."""
import sys
exec(open(sys.argv[3], encoding='utf8').read())   # helpers: find, set_tf, st, num, notes, clear, box, text, line, circle, colours

src, out = sys.argv[1], sys.argv[2]
p = Presentation(src)
SL = p.slides
FOOT = "FSC1 BA 組會｜McKinsey UWOS 文章分享（資料來源：McKinsey & Company, 2026）"

def header_body(s, x, y, w, head, fill, fg, lines, body_h, size=11, name=""):
    box(s, x, y, w, 0.36, head, fill, fg, 12, True, name=name + " head")
    box(s, x, y + 0.36, w, body_h, lines, WHITE, TEXT, size, False, line=LGREY, align=PP_ALIGN.LEFT, name=name + " body", sub_size=size)

def prep(s, title, sub, foot, n):
    clear(s, {2, 6, 9, 12})
    st(s, 6, title)
    st(s, 9, sub)
    find(s, 9).height = Inches(0.85)
    st(s, 12, foot)
    num(s, 2, n)

# ================================================================ 1 Why + What
s = SL[0]
prep(s, "核保流程十年沒變，Agentic AI 讓它可以重新設計成 UWOS",
     "UWOS（Underwriting Operating System）不是再加一個工具，而是一套新的作業系統：由一個智慧層統籌從受理、分流、風險選擇、定價到出單的流程，人只在需要判斷的地方介入。",
     FOOT, 1)
header_body(s, 0.48, 2.35, 4.45, "過去：逐案人工處理", GREY, WHITE,
            ["・送件在佇列中排隊等人處理", "・核保人員讀信、摘資料、追補缺件", "・案件靠人工移動，常要數天到數週"], 1.0, name="Past")
header_body(s, 0.48, 3.85, 4.45, "壓力：規模要變大，成本不能加", MID, WHITE,
            ["・人才短缺", "・流程零碎，又受限於舊系統"], 0.72, name="Pressure")
header_body(s, 0.48, 5.07, 4.45, "轉折點：Agentic AI 能跑多步驟流程", ORANGE, WHITE,
            ["讀取送件、核對證據、調出過去的類似案例、準備核保建議"], 0.72, name="Turn")
box(s, 5.05, 4.0, 0.38, 0.6, "", ORANGE, shape=MSO_SHAPE.CHEVRON, name="Arrow")
# right: UWOS as an operating system
box(s, 5.6, 2.35, 7.25, 0.62, ["智慧層（nerve center）", "統一管理整個核保環境，而不是一堆彼此不相連的介面"],
    ORANGE, WHITE, 15, True, MSO_SHAPE.ROUNDED_RECTANGLE, name="Intelligence layer", sub_size=11)
domains = [("① 送件受理", "從收件匣到可直接決策的案件"), ("② 風險選擇", "系統主導，關鍵處由人負責"), ("③ 定價", "透明、有彈性的價格區間"),
           ("④ 報價、承保確認與出單", "精簡執行、自動履約"), ("⑤ 業務組合管理", "從定期檢討到動態決策"), ("⑥ 營運績效管理", "內建持續改善")]
bw, bh, gx = 2.31, 1.05, 0.16
for i, (h, d) in enumerate(domains):
    r, c = divmod(i, 3)
    x, y = 5.6 + c * (bw + gx), 3.2 + r * (bh + 0.15)
    line(s, x + bw / 2, 2.97, x + bw / 2, y, LIGHT, 1) if r == 0 else None
    box(s, x, y, bw, bh, [h, d], CREAM, TEXT, 12, True, MSO_SHAPE.ROUNDED_RECTANGLE, line=LIGHT, lw=1.25, name="Domain " + h, sub_size=10)
box(s, 5.6, 5.75, 7.25, 0.82, ["六大領域共 45 項能力，再加上 5 項跨領域要求",
                               "可解釋與可追溯｜信心程度與資料來源｜授權與人工推翻｜回饋迴路｜人工例外處理"],
    PALE, TEXT, 12, True, align=PP_ALIGN.LEFT, name="Capabilities", sub_size=11)
notes(s, ["【約 1.5 分鐘】先講大家都熟悉的現況：多數核保流程和十年前差不多，送件在佇列裡排隊，核保人員讀信、摘資料、追缺件，案件靠人工在各階段移動，常常要好幾天甚至好幾週。",
          "同時壓力很大：規模要變大但成本不能加、人才短缺、流程零碎又受限舊系統。",
          "轉折點是 Agentic AI 已經能執行多步驟流程：讀取送件、核對證據、調出類似案例、準備建議。",
          "所以 McKinsey 提出 UWOS。它刻意叫「作業系統」：不是再加一個工具，而是一個新的底盤，由一個智慧層統一管理整個核保環境。",
          "右邊是它拆出的六大領域，從受理一路到營運績效管理，共 45 項能力，再加上可解釋、授權與人工推翻等 5 項跨領域要求。"])

# ================================================================ 2 How it works
s = SL[1]
prep(s, "案件分三條車道，人從處理個案轉為監督與例外處理",
     "案件依複雜度、系統信心程度與所需核保授權層級動態分派：簡單的直接通過、中等的由人快速確認、複雜的仍由專家主導；三條車道都會從人的回饋持續學習。",
     FOOT, 2)
circle(s, 1.0, 4.3, 0.95, "案件", ORANGE, WHITE, 14, name="Case")
box(s, 1.75, 3.45, 1.65, 1.7, ["分派依據", "複雜度", "信心程度", "授權層級"], DARK, WHITE, 13, True, MSO_SHAPE.ROUNDED_RECTANGLE, name="Router", sub_size=12)
line(s, 1.48, 4.3, 1.75, 4.3, GREY, 1.5)
lanes = [("直通車道", "簡單、可重複", "在風險胃納、授權與信心門檻內，系統完成受理到出單，人幾乎不介入", ORANGE, WHITE),
         ("輔助決策車道", "中等複雜度", "系統整理事實、標出不確定處並提出建議，人快速核准、修改或拒絕", MID, WHITE),
         ("專家判斷車道", "複雜、高價值或策略性", "系統備好證據與選項，核保專家主導判斷與談判", DARK, WHITE)]
for i, (name_, who, what, fill, fg) in enumerate(lanes):
    y = 2.4 + i * 1.3
    line(s, 3.4, 4.3, 3.75, y + 0.55, fill, 2)
    box(s, 3.75, y, 1.6, 1.1, [name_, who], fill, fg, 13, True, name="Lane " + name_, sub_size=10)
    box(s, 5.35, y, 3.05, 1.1, what, WHITE, TEXT, 11, False, line=fill, lw=1.25, align=PP_ALIGN.LEFT, name="Lane desc " + name_)
box(s, 0.48, 6.38, 7.92, 0.52, "↺ 回饋迴路：核保結果、理賠經驗、經紀人行為與價格適足性回到系統，持續修正規則、門檻與分派方式",
    CREAM, TEXT, 11, True, line=LIGHT, dash=True, align=PP_ALIGN.LEFT, name="Feedback loop")
# right: roles + benefits
box(s, 8.7, 2.4, 4.15, 0.4, "人的角色改變，但沒有消失", DARK, WHITE, 13, True, name="Roles head")
roles = [("核保主管", "處理個案 → 監督業務組合、確保核保品質"), ("資深專家", "處理大量個案 → 專注真正需要判斷的例外"), ("AI 代理", "從旁輔助 → 承擔大部分處理工作")]
for i, (r_, d) in enumerate(roles):
    y = 2.9 + i * 0.88
    box(s, 8.7, y, 1.25, 0.78, r_, LGREY, TEXT, 12, True, name="Role " + r_)
    box(s, 9.95, y, 2.9, 0.78, d, WHITE, TEXT, 11, False, line=LGREY, align=PP_ALIGN.LEFT, name="Role desc " + r_)
box(s, 8.7, 5.6, 4.15, 0.34, "三項效益（原文為定性描述）", MID, WHITE, 11, True, name="Benefit head")
for i, (h, d) in enumerate([("速度", "決策更快"), ("品質", "更一致、有依據"), ("效率", "少重工與交接")]):
    box(s, 8.7 + i * 1.4, 6.0, 1.33, 0.9, [h, d], PALE, TEXT, 13, True, MSO_SHAPE.ROUNDED_RECTANGLE, name="Benefit " + h, sub_size=10)
notes(s, ["【約 1.5 分鐘】UWOS 怎麼運作？案件進來後，依三個條件動態分派：複雜度、系統的信心程度，以及需要的核保授權層級。",
          "簡單、可重複的走直通車道：在風險胃納、授權與信心門檻內，系統一路做到出單，人幾乎不介入。中等複雜的走輔助決策車道：系統整理事實、標出不確定處並提出建議，人快速核准、修改或拒絕。複雜或策略性的走專家判斷車道：系統備好證據與選項，但仍由核保專家主導。",
          "所以「AI 代理優先」不等於全自動。人的角色改變了：核保主管轉為監督業務組合，資深專家專注真正需要判斷的例外，AI 代理承擔大部分處理工作。",
          "三條車道都會從人的回饋持續學習。效益是速度、品質和效率，原文沒有給具體數字。"])

# ================================================================ 3 How to start + so what for BA
s = SL[2]
prep(s, "先選燈塔案例逐步擴大，BA 要把「誰做、誰判斷」寫進需求",
     "McKinsey 建議不要等企業資料模型完美才開始，而是先從高案件量、資料齊全的流程切入；保險業本身也正從一體成形走向模組化，能力可以一塊一塊上線。",
     "資料來源：McKinsey & Company, 2026；模組化補充：BlackRock, 2026 Global Insurance Report；BA 做法為我們的解讀", 3)
steps = [("① 選一個燈塔案例", "送件頻繁、資料齊全，處理週期或一致性很重要的險種、客群或續保業務"),
         ("② 建立最低限度資料基礎", "只做第一批流程需要的文件、欄位、規則、定價工具與決策紀錄"),
         ("③ 定義控制機制", "信心門檻、授權規則、人工推翻流程，以及人在迴圈內的角色"),
         ("④ 啟動目標流程", "先代理化 1–2 個高影響領域，例如受理、風險選擇或定價")]
fills = [(ORANGE, WHITE), (MID, WHITE), (LIGHT, TEXT), (DARK, WHITE)]
sw = 3.0
for i, ((h, d), (fill, fg)) in enumerate(zip(steps, fills)):
    x = 0.48 + i * (sw + 0.12)
    box(s, x, 2.35, sw, 0.5, h, fill, fg, 13, True, MSO_SHAPE.PENTAGON, name="Step " + h)
    box(s, x, 2.9, sw - 0.15, 0.9, d, CREAM, TEXT, 11, False, line=LIGHT, align=PP_ALIGN.LEFT, name="Step desc " + h)
# bottom left: modular supplement
box(s, 0.48, 4.1, 5.1, 0.38, "補充：保險業正從一體成形走向模組化", GREY, WHITE, 12, True, name="Modular head")
for i, (h, d) in enumerate([("以前：一體成形", "一家公司從頭做到尾，系統綁在一起，要改就整套大改"),
                            ("現在：組合積木", "核心自己做、其他找夥伴，可以一塊一塊替換")]):
    y = 4.58 + i * 0.75
    box(s, 0.48, y, 1.55, 0.65, h, LGREY, TEXT, 11, True, name="Mod " + h)
    box(s, 2.03, y, 3.55, 0.65, d, WHITE, TEXT, 11, False, line=LGREY, align=PP_ALIGN.LEFT, name="Mod desc " + h)
text(s, 0.48, 6.1, 5.1, 0.8, "“Insurers are transitioning from vertically integrated operating models toward more modular architectures.” — BlackRock, 2026 Global Insurance Report",
     10, GREY, name="Modular quote")
# bottom right: BA takeaways
box(s, 5.85, 4.1, 7.0, 0.38, "對 BA 的三個可應用做法", ORANGE, WHITE, 12, True, name="BA head")
for i, t in enumerate(["寫需求時，標出每一步是「系統自動」、「AI 輔助＋人確認」或「人判斷」",
                       "AI 產出要可追溯：保留依據與前例，人工 review 才有基礎",
                       "先挑一個高件量、資料齊全的流程試做，驗證後再擴大"]):
    y = 4.58 + i * 0.62
    box(s, 5.85, y, 0.5, 0.52, str(i + 1), ORANGE, WHITE, 16, True, MSO_SHAPE.SNIP_2_DIAG_RECTANGLE, name=f"BA num {i+1}")
    box(s, 6.4, y, 6.45, 0.52, t, CREAM, TEXT, 12, True, line=LIGHT, align=PP_ALIGN.LEFT, name=f"BA {i+1}")
text(s, 5.85, 6.48, 7.0, 0.42, "原文結語：先行動的保險公司，將主導未來十年的速度、服務與核保紀律。", 11, DARK, True, name="Closing")
notes(s, ["【約 1.5 分鐘】怎麼開始？McKinsey 給了四個步驟：先選一個燈塔案例，挑送件頻繁、資料齊全的險種或續保業務；只建立第一批流程需要的最低資料基礎，不要等整個企業資料模型完美；先定義控制機制，包括信心門檻、授權規則和人工推翻流程；最後先把一到兩個高影響的流程代理化。",
          "左下是我補充的觀察，不是 McKinsey 原文：BlackRock 今年的全球保險報告指出，保險業正從一體成形走向模組化，像組積木一樣，所以 UWOS 的能力也可以一塊一塊上線。",
          "對我們 BA 來說，我覺得有三個可以直接用的做法：寫需求時標出每一步是系統自動、AI 輔助加人確認，還是人判斷；AI 產出要可追溯；先挑一個流程試做，驗證後再擴大。",
          "原文的結語是：先行動的保險公司，將主導未來十年的速度、服務與核保紀律。這也帶到下一段：要讓 AI 幫得上忙，第一步是把意圖說清楚。"])

for sl in SL:
    for e in [e for e in sl._element.iter(qn('p:extLst')) if len(e) == 0]:
        e.getparent().remove(e)
p.save(out)
print("saved", out)
