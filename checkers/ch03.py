"""第3章 章末課題(輸出額・輸入額の寄与度・寄与率と、寄与度のグラフ)のチェッカー。
grader.py と同じフォルダの checkers/ に置くと読み込まれる(Webアプリでも publish.py でコピーされる)。

3つの項目を「できている/不十分/できていない」で判定する。
- 計算: 輸出・輸入の寄与度・寄与率(4つの表)の計算結果が正しいか(絶対参照は問わない。使っていなければ注意のみ。表頭(年)がない表があれば「不十分」)
- グラフ: 輸出・輸入の寄与度のグラフ(内訳は積み上げ縦棒、総額は折れ線、横軸のラベルは「下端/左端」、凡例は右)。別のファイルのデータを参照するグラフは「できていない」
- 考察: 字数と語句(輸出・輸入の両方、寄与度・寄与率への言及、具体的な品目名)
評価: できていない項目が 0→S、1→A、2→C、3→D。「不十分」が1つでもあれば1段階下げる(下限D)。
ただし、作成した表の計算結果の大半(5割超)が誤り、または寄与度・寄与率のどちらかが1つも正しくなければ、計算が理解できていないので、ほかの項目にかかわらずD(再提出)。
授業で扱っていない関数(IFERRORなど)、輸出の表で輸入のデータを参照するなどの不自然な式、3枚以上のグラフは、先生向けに「要確認」とする(評価・コメントには影響しない)。
"""
import re
import zipfile
from collections import Counter
from openpyxl import load_workbook

ITEMS = ["食料品及び動物", "飲料及びたばこ", "食料に適さない原材料", "鉱物性燃料", "動植物性油脂",
         "化学製品", "原料別製品", "機械類及び輸送用機器", "雑製品", "特殊取扱品"]
TABLES = {"exp_deg": "輸出額の寄与度", "imp_deg": "輸入額の寄与度", "exp_rat": "輸出額の寄与率", "imp_rat": "輸入額の寄与率"}
CALC_OK, CALC_HALF = 0.95, 0.5          # 正しいセルの割合: 95%以上=できている、50%以上=不十分、未満=できていない
MIN_ESSAY, MIN_ESSAY_NONE, NEED_ITEMS = 150, 10, 2
ITEM_WORDS = ["食料品", "飲料", "原材料", "鉱物性燃料", "燃料", "油脂", "化学製品", "原料別製品", "機械", "輸送用機器", "雑製品", "特殊取扱品"]
NOTE_PREFIX = "寄与度・寄与率の分析は"     # 模範解答の「注意事項」のテキストボックス(考察に数えない)
ORDER = ["S", "A", "B", "C", "D"]
ALLOWED_FUNCS = {"SUM"}                 # 寄与度・寄与率の表で使ってよい関数(これ以外は「授業で扱っていない関数」として先生向けに注意する)

def register(api):
    LABELS, COMMENTS, nl = api.LABELS, api.COMMENTS, api.norm_label
    LABELS.update({
        "C3_MULTI_SHEET": "シートが複数ある",
        "C3_HARDCODED": "寄与度・寄与率を数式でなく数値で入力している",
        "C3_NO_TABLE": "寄与度・寄与率の表が見つからない",
        "C3_WRONG": "寄与度・寄与率の計算結果に誤りがある",
        "C3_MISSING": "寄与度・寄与率の表が不足している",
        "C3_MOSTLY_WRONG": "寄与度・寄与率の大半が誤り(計算の理解が不十分→D)",
        "C3_KIND_WRONG_DEG": "寄与度が1つも正しくない(寄与度の理解が不十分→D)",
        "C3_KIND_WRONG_RAT": "寄与率が1つも正しくない(寄与率の理解が不十分→D)",
        "C3_ODD_FUNC": "授業で扱っていない関数を使っている(要確認・注意のみ)",
        "C3_ODD_REF": "不自然な式がある(輸出の表で輸入のデータを参照する、総額の行だけ分子と分母が同じ式になっているなど。要確認・注意のみ)",
        "C3_EXTRA_CHARTS": "グラフが3枚以上ある(同じグラフの重複など。要確認・注意のみ)",
        "C3_NO_ABS": "絶対参照を使っていない(注意のみ)",
        "C3_NO_HEADER": "表頭(年)がない表がある(計算は「不十分」)",
        "C3_YEAR_SHIFT": "表頭の年と値が1列ずれている(計算は「不十分」)",
        "C3_NO_X100": "×100 していない(パーセントスタイルでもない)表がある(計算は「不十分」)",
        "C3_NO_CHART": "寄与度のグラフがない",
        "C3_ONE_CHART": "寄与度のグラフが1つしかない",
        "C3_CHART_DATA": "グラフのデータ範囲が寄与度の表になっていない",
        "C3_CHART_EXTERNAL": "グラフが別のファイルのデータを参照している(グラフは「できていない」)",
        "C3_CHART_BAR": "内訳が積み上げ縦棒になっていない",
        "C3_CHART_LINE": "総額が折れ線になっていない",
        "C3_CHART_AXIS": "横軸のラベルの位置が「下端/左端」になっていない",
        "C3_CHART_LEGEND": "凡例の位置が右になっていない",
        "C3_NO_ESSAY": "考察がない",
        "C3_SHORT_ESSAY": "考察が短い",
        "C3_ESSAY_BOTH": "考察で輸出・輸入の両方に触れていない",
        "C3_ESSAY_KIYO": "考察で寄与度・寄与率に触れていない",
        "C3_ESSAY_ITEMS": "考察で具体的な品目に触れていない",
        "C3_ESSAY_IN_CELL": "考察をテキストボックスでなくセルに書いている(注意のみ)",
    })
    COMMENTS.update({
        "C3_MULTI_SHEET": "提出するシートは、課題のシート1枚だけにしましょう。",
        "C3_HARDCODED": "寄与度・寄与率が数値で入力されています。セル参照を使った数式で計算しましょう。",
        "C3_NO_TABLE": "寄与度・寄与率の表が見つかりませんでした。輸出・輸入それぞれの寄与度と寄与率の表を作成しましょう。",
        "C3_WRONG": "{items}の計算結果が正しくない箇所があります。寄与度は「(今年の値−前年の値)÷前年の総額×100」、寄与率は「(今年の値−前年の値)÷(今年の総額−前年の総額)×100」です。",
        "C3_KIND_WRONG_DEG": "寄与度が正しく計算されていません。寄与度は「(今年の値−前年の値)÷前年の総額×100」です。寄与度の求め方を確認して、再提出してください。",
        "C3_KIND_WRONG_RAT": "寄与率が正しく計算されていません。寄与率は「(今年の値−前年の値)÷(今年の総額−前年の総額)×100」です。寄与率の求め方を確認して、再提出してください。",
        "C3_MOSTLY_WRONG": "寄与度・寄与率の大半が正しく計算されていません。寄与度と寄与率の求め方を確認して、再提出してください。",
        "C3_MISSING": "{items}の表が見つかりませんでした。輸出・輸入それぞれについて、寄与度と寄与率の両方を計算しましょう。",
        "C3_NO_X100": "{items}の表で、×100 していません。数式の最後に「*100」を付けて計算しましょう。",
        "C3_YEAR_SHIFT": "{items}の表で、表頭の年と値が1列ずれています。たとえば2010年の寄与度(2009年から2010年への変化)は、2010年の欄に入れましょう。",
        "C3_NO_HEADER": "{items}の表に表頭(年)がありません。どの年の値かわかるように、表の上に年を入力しましょう。",
        "C3_NO_ABS": "総額の行を B$13 のように行を固定した絶対参照にすると、1つの式をコピーするだけで表全体を計算できます。",
        "C3_NO_CHART": "寄与度のグラフがありません。輸出・輸入それぞれの寄与度を、グラフにしましょう。",
        "C3_ONE_CHART": "寄与度のグラフが1つしかありません。輸出と輸入の両方のグラフを作成しましょう。",
        "C3_CHART_DATA": "グラフには、寄与度の表のデータを使いましょう。",
        "C3_CHART_EXTERNAL": "グラフが、このファイルではなく別のファイルのデータを参照しています。提出するファイルの寄与度の表を選んで、グラフを作り直しましょう。",
        "C3_CHART_BAR": "{items}のグラフで、品目の寄与度を積み上げ縦棒グラフにしましょう。",
        "C3_CHART_LINE": "{items}のグラフで、総額(全体の伸び率)を折れ線グラフにしましょう。",
        "C3_CHART_AXIS": "{items}のグラフで、横軸のラベルの位置を「下端/左端」にすると、マイナスの棒と重ならず読みやすくなります。",
        "C3_CHART_LEGEND": "{items}のグラフで、凡例の位置を右にしましょう。",
        "C3_NO_ESSAY": "考察が書かれていません。寄与度・寄与率の計算結果から読み取れることを、テキストボックスにまとめましょう。",
        "C3_SHORT_ESSAY": "考察をもう少し詳しく書いてみましょう。",
        "C3_ESSAY_BOTH": "輸出と輸入の両方の動きについて考察しましょう。",
        "C3_ESSAY_KIYO": "どの品目が総額の増減に大きく寄与したか(寄与度・寄与率)を読み取ってみましょう。",
        "C3_ESSAY_ITEMS": "「機械類及び輸送用機器」「鉱物性燃料」など、具体的な品目を挙げて考察しましょう。",
        "C3_ESSAY_IN_CELL": "考察はセルではなく、テキストボックスに書きましょう(今回はセルの文章を考察として評価しています)。",
    })
    ITEMN = {nl(x) for x in ITEMS}

    def num(v): return isinstance(v, (int, float)) and not isinstance(v, bool)

    def is_item(v):
        t = nl(v)
        return t in ITEMN or bool(re.fullmatch(r"(輸出|輸入)?総額|合計|総計", t))

    def blocks(ws, r0, r1):
        """A列に品目名が10行+総額が並ぶまとまり(表)を探す。[(先頭行, 行数)]"""
        out, r = [], r0
        while r <= r1:
            if nl(ws.cell(r, 1).value) == nl(ITEMS[0]):
                k = 0
                while k < 11 and is_item(ws.cell(r + k, 1).value): k += 1
                if k >= 10: out.append((r, k)); r += k; continue
            r += 1
        return out

    def year_cols(wsv, ws, hr):
        """表頭(年)の行から、年→列の対応を作る。"""
        m = {}
        for c in range(2, 40):
            v = wsv.cell(hr, c).value
            if num(v) and 1990 <= v <= 2100: m[int(v)] = c
        return m

    def essay_of(path, ws):
        boxes = []                                     # テキストボックスごとに読み、「注意事項」のボックスは丸ごと除く
        with zipfile.ZipFile(path) as z:
            for nm in z.namelist():
                if nm.startswith("xl/drawings/drawing") and nm.endswith(".xml"):
                    for sp in re.split(r"<xdr:(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)", z.read(nm).decode("utf8", "ignore"))[1:]:
                        t = "\n".join("".join(re.findall(r"<a:t>(.*?)</a:t>", q, flags=re.S)) for q in re.findall(r"<a:p>.*?</a:p>", sp, flags=re.S)).strip()
                        if t and not nl(t).startswith(nl(NOTE_PREFIX)): boxes.append(t)
        tb = "\n".join(boxes)
        cells = []
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or v.startswith("="): continue
                t = nl(v)
                if len(t) < 2 or "。" not in t and (c.column == 1 or len(t) < 20): continue      # 表題・品目名・見出しなど
                if re.match(r"(単位|出所|出典|資料|注[:：\s1-9(（]|注$)", t): continue
                cells.append(v.strip())
        cell_text = "\n".join(cells)
        if len(nl(cell_text)) >= MIN_ESSAY_NONE and len(nl(tb)) < MIN_ESSAY:
            return (tb + "\n" + cell_text).strip(), True
        return tb, False

    def charts(path):
        """ブック内のグラフの、棒/折れ線の系列(値の範囲)と、横軸ラベル・凡例の位置。"""
        out = []
        with zipfile.ZipFile(path) as z:
            for n in sorted(x for x in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", x)):
                x = z.read(n).decode("utf8", "ignore")
                ser = lambda body: re.findall(r"<c:val>.*?<c:f>([^<]+)</c:f>", body, re.S)
                bar = [(g, ser(b)) for b, g in [(m.group(1), m.group(2)) for m in re.finditer(r"<c:barChart>(.*?<c:grouping val=\"(\w+)\".*?)</c:barChart>", x, re.S)]]
                bdir = re.findall(r"<c:barDir val=\"(\w+)\"", x)
                line = [ser(m.group(1)) for m in re.finditer(r"<c:lineChart>(.*?)</c:lineChart>", x, re.S)]
                cat = re.search(r"<c:catAx>(.*?)</c:catAx>", x, re.S)
                tick = re.search(r"<c:tickLblPos val=\"(\w+)\"", cat.group(1)).group(1) if cat and "<c:tickLblPos" in cat.group(1) else "nextTo"
                lg = re.search(r"<c:legend>(.*?)</c:legend>", x, re.S)
                pos = (re.search(r"<c:legendPos val=\"(\w+)\"", lg.group(1)) or [None, "r"])[1] if lg else None
                out.append({"bar": bar, "bardir": bdir, "line": [s for l in line for s in l], "tick": tick, "legend": pos,
                            "external": bool(re.search(r"<c:f>[^<]*\[\d+\]", x))})     # 別のブックを参照している([1]Sheet!$B$3 のような参照)
        return out

    def rows_of(ref):
        m = re.search(r"\$?[A-Z]{1,3}\$?(\d+)(?::\$?[A-Z]{1,3}\$?(\d+))?$", ref)
        return {int(m.group(1)), int(m.group(2) or m.group(1))} if m else set()

    @api.checker(3)
    def check3(path, ref):
        wb = load_workbook(path); ws = wb.worksheets[0]
        wsv = load_workbook(path, data_only=True).worksheets[0]
        iss, det = ([ "C3_MULTI_SHEET" ] if len(wb.worksheets) > 1 else []), {}
        # ── 元データ(輸出・輸入の表)
        src = blocks(ws, 1, 40)
        if len(src) < 2:
            return "評価外", iss + ["C3_NO_TABLE"], {}
        (er, _), (ir, _) = src[0], src[1]
        sy = {"exp": year_cols(wsv, ws, er - 1), "imp": year_cols(wsv, ws, ir - 1)}
        srow = {"exp": er, "imp": ir}
        def sval(kind, k, y):
            c = sy[kind].get(y); v = wsv.cell(srow[kind] + k, c).value if c else None
            return v if num(v) else None
        def expect(t, k, y):
            kind = t[:3]; a, b = sval(kind, k, y), sval(kind, k, y - 1); ta, tb = sval(kind, 10, y), sval(kind, 10, y - 1)
            if None in (a, b, ta, tb): return None
            if t.endswith("deg"): return (a - b) / tb * 100 if tb else None
            return (a - b) / (ta - tb) * 100 if ta != tb else None
        # ── 学生の寄与度・寄与率の表
        found, cnt, noheader, shifted = {}, Counter(), [], []
        odd_funcs, odd_ref = set(), set()
        for r0, n in blocks(ws, srow["imp"] + 11, ws.max_row):
            ycol = year_cols(wsv, ws, r0 - 1)
            has_header = bool(ycol)
            # 表頭(年)がない表は、年と列の対応を、元データと同じ並び(B列=最初の年)や、1〜2列ずらした並びで試し、値が最も合うものを使う
            cands = [ycol] if ycol else [{2010 + i: 2 + i + off for i in range(16)} for off in (0, 1, 2)] + [sy["exp"]]
            if ycol: cands += [{y: c + d for y, c in ycol.items() if c + d >= 2} for d in (-1, 1)]   # 表頭の年と1列ずれた位置に値を入れた表(2010年の値を2009年の欄に、など)
            best = best0 = None
            for yc in cands:
                for t in TABLES:
                    if t in found: continue
                    ok = sum(1 for k in range(n) for y, c in yc.items()
                             if (e := expect(t, k, y)) is not None and num(v := wsv.cell(r0 + k, c).value) and (abs(v - e) <= 0.006 or abs(v - e / 100) <= 0.00006))
                    if best is None or ok > best[1]: best = (t, ok, yc)
                    if yc is cands[0] and (best0 is None or ok > best0[1]): best0 = (t, ok, yc)
            if has_header and best is not None and best[2] is not cands[0] and (best[1] < n or best[1] < 2 * (best0[1] if best0 else 0)):
                best = best0                                   # ずらすと偶然いくつか合うだけ(1列分=品目数に満たない) → ずれではなく計算の誤りとして、表頭どおりに照合する
            if best is not None:
                if has_header and best[2] is not cands[0]:
                    shifted.append(best[0])
                ycol = best[2]
            if best is None: continue
            t = best[0]
            if best[1] == 0:                                   # 値が1つも合わない表は、見出しから種類を推測する
                title = "".join(nl(ws.cell(r, 1).value) for r in range(r0 - 3, r0))
                guess = [x for x in TABLES if x not in found and TABLES[x][:2] in title and TABLES[x][-3:] in title]
                if guess: t = guess[0]
            found[t] = (r0, n, ycol)
            if not has_header: noheader.append(t)
            for k in range(n):
                for y, c in ycol.items():
                    e, cell, v = expect(t, k, y), ws.cell(r0 + k, c), wsv.cell(r0 + k, c).value
                    if e is None: continue
                    if num(cell.value): cnt["hard"] += 1; continue
                    if not (isinstance(cell.value, str) and cell.value.startswith("=")): cnt["empty"] += 1; continue
                    good = num(v) and (abs(v - e) <= 0.006 or abs(v - e / 100) <= 0.00006)
                    cnt["ok" if good else "wrong"] += 1; cnt[f"wrong_{t}"] += not good
                    if good:
                        cnt[f"ok_{t}"] += 1
                        cnt[f"no100_{t}"] += abs(v - e) > 0.006 and "%" not in str(cell.number_format)   # ×100 しておらず、パーセントスタイルでもない
                    cnt["abs"] += "$" in cell.value
                    if k == n - 1 and re.search(r"\(([^()]+)\)\s*/\s*\(\1\)", cell.value): odd_ref.add(TABLES[t] + "の総額の行")   # =(C$28-B$28)/(C$28-B$28) のように、分子と分母が同じ(内訳の式と違う)
                    odd_funcs.update(f for f in re.findall(r"([A-Z][A-Z0-9.]*)\(", cell.value.upper()) if f not in ALLOWED_FUNCS)
                    other = srow["imp" if t.startswith("exp") else "exp"]          # 輸出の表が輸入のデータを参照している(またはその逆)
                    if any(other <= int(x) <= other + 10 for x in re.findall(r"\$?[A-Z]{1,2}\$?(\d+)", cell.value)): odd_ref.add(TABLES[t])
        total = len(TABLES) * 11 * 16
        missing = [TABLES[t] for t in TABLES if t not in found]
        mostly_wrong = False
        if cnt["hard"]: calc = "NG"; iss.append("C3_HARDCODED")
        elif not found: calc = "NG"; iss.append("C3_NO_TABLE")
        else:
            ratio = cnt["ok"] / total
            calc = "OK" if ratio >= CALC_OK else "HALF" if ratio >= CALC_HALF else "NG"
            w = [TABLES[t] for t in TABLES if cnt[f"wrong_{t}"]]
            mostly_wrong = cnt["wrong"] / max(cnt["ok"] + cnt["wrong"], 1) > 0.5     # 作成した表の大半が誤り → 理解不足
            if mostly_wrong: iss.append("C3_MOSTLY_WRONG")
            else:                                           # 寄与度(または寄与率)が1つも正しくない → その考え方が理解できていない → D
                for kind in ("deg", "rat"):
                    ts = [t for t in TABLES if t.endswith(kind) and t in found]
                    if ts and not sum(cnt[f"ok_{t}"] for t in ts) and sum(cnt[f"wrong_{t}"] for t in ts):
                        mostly_wrong = True; iss.append(f"C3_KIND_WRONG_{kind.upper()}")
                        w = [x for x in w if x not in [TABLES[t] for t in ts]]
                if w: iss.append("C3_WRONG@" + ",".join(w))
            if missing: iss.append("C3_MISSING@" + ",".join(missing))
            no100 = [t for t in TABLES if cnt[f"ok_{t}"] and cnt[f"no100_{t}"] >= cnt[f"ok_{t}"] / 2]
            if no100:                                       # ×100 していない(パーセントスタイルでもない)表 → 計算は「不十分」まで
                iss.append("C3_NO_X100@" + ",".join(TABLES[t] for t in no100))
                if calc == "OK": calc = "HALF"
            if shifted:                                     # 表頭の年と値が1列ずれている表 → 計算は「不十分」まで
                iss.append("C3_YEAR_SHIFT@" + ",".join(TABLES[t] for t in TABLES if t in shifted))
                if calc == "OK": calc = "HALF"
            if noheader:                                    # 表頭(年)がない表 → 計算は「不十分」まで
                iss.append("C3_NO_HEADER@" + ",".join(TABLES[t] for t in TABLES if t in noheader))
                if calc == "OK": calc = "HALF"
            if cnt["ok"] + cnt["wrong"] and cnt["abs"] / (cnt["ok"] + cnt["wrong"]) < 0.5: iss.append("C3_NO_ABS")
        # 不自然な式(教えていない関数、輸出の表で輸入のデータを参照するなど)→ 先生向けの注意のみ(学生へのコメント・評価には影響しない)
        if odd_funcs: iss.append("C3_ODD_FUNC@" + ",".join(sorted(odd_funcs)))
        if odd_ref: iss.append("C3_ODD_REF@" + ",".join(sorted(odd_ref, key=lambda x: (list(TABLES.values()).index(x[:7]) if x[:7] in TABLES.values() else 9, x))))
        # ── グラフ
        degrows = {t: set(range(found[t][0], found[t][0] + found[t][1])) for t in ("exp_deg", "imp_deg") if t in found}
        ch_ok = {}
        probs = Counter()
        for ch in charts(path):
            refs = [s for _, ss in ch["bar"] for s in ss] + ch["line"]
            rows = set().union(*(rows_of(s) for s in refs)) if refs else set()
            kind = next((t for t, rr in degrows.items() if rows and rows <= rr), None)
            if kind is None:
                kind = next((t for t in ("exp_deg", "imp_deg") if t not in ch_ok), "exp_deg"); probs["data"] += 1
            name = "輸出" if kind == "exp_deg" else "輸入"
            p = set()
            stacked = [ss for g, ss in ch["bar"] if g == "stacked"]
            if not stacked or "bar" in ch["bardir"] or sum(len(s) for s in stacked) < 8: p.add("bar")
            line_rows = set().union(*(rows_of(s) for s in ch["line"])) if ch["line"] else set()
            tot = (found[kind][0] + found[kind][1] - 1) if kind in found else None
            if not ch["line"] or (tot and tot not in line_rows): p.add("line")
            if ch["tick"] != "low": p.add("axis")
            if ch["legend"] != "r": p.add("legend")
            ch_ok[kind] = p
            for x in p: probs[(x, name)] += 1
        ext = [ch for ch in charts(path) if ch["external"]]
        if len(charts(path)) > 2: iss.append(f"C3_EXTRA_CHARTS@{len(charts(path))}枚")    # 先生向けの注意のみ
        if not ch_ok: chart = "NG"; iss.append("C3_NO_CHART")
        elif ext: chart = "NG"; iss.append("C3_CHART_EXTERNAL")       # 別のファイルのデータで作ったグラフ → できていない
        else:
            chart = "OK"
            if len(ch_ok) < 2: chart = "HALF"; iss.append("C3_ONE_CHART")
            if probs["data"]: chart = "HALF"; iss.append("C3_CHART_DATA")
            for x, code in (("bar", "C3_CHART_BAR"), ("line", "C3_CHART_LINE"), ("axis", "C3_CHART_AXIS"), ("legend", "C3_CHART_LEGEND")):
                names = [nm for nm in ("輸出", "輸入") if probs[(x, nm)]]
                if names: chart = "HALF"; iss.append(code + "@" + ",".join(f"{nm}の寄与度" for nm in names))
        # ── 考察
        text, in_cell = essay_of(path, ws)
        n = len(nl(text))
        ess_codes = ["C3_ESSAY_IN_CELL"] if in_cell else []
        if n < MIN_ESSAY_NONE: essay = "NG"; ess_codes.append("C3_NO_ESSAY")
        else:
            lack = []
            if n < MIN_ESSAY: lack.append("C3_SHORT_ESSAY")
            if not ("輸出" in text and "輸入" in text): lack.append("C3_ESSAY_BOTH")
            if "寄与" not in text: lack.append("C3_ESSAY_KIYO")
            if len({w for w in ITEM_WORDS if w in text}) < NEED_ITEMS: lack.append("C3_ESSAY_ITEMS")
            essay = "HALF" if lack else "OK"; ess_codes += lack
        iss += ess_codes                                       # コメントは計算 → グラフ → 考察の順
        # ── 評価
        st = [calc, chart, essay]
        ng = st.count("NG")
        i = {0: 0, 1: 1, 2: 3, 3: 4}[ng] + (1 if "HALF" in st else 0)
        grade = "D" if mostly_wrong else ORDER[min(i, 4)]
        J = {"OK": "できている", "HALF": "不十分", "NG": "できていない"}
        det = {"計算": J[calc], "グラフ": J[chart], "考察": J[essay], "考察文字数": n} | {f"n_{k}": v for k, v in cnt.items() if not k.startswith(("wrong_", "ok_", "no100_"))}
        return grade, iss, det
