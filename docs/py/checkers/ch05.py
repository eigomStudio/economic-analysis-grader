"""第5章 章末課題(賃金構造基本統計調査を用いた、年齢→年収の単回帰分析)のチェッカー。
女性の回帰分析は授業内で提示済みのため、学生が提出するのは男性の回帰分析の結果(Excelの「データ分析」→
「回帰分析」の出力、新規シート)のみ。考察では、授業で示された女性の結果との比較が求められる。
配布データ(男性の年齢階級別の年間給与額)は全員共通のため、主要な数値を模範解答と数値で照合する
(課題2〜4のように学生自身のデータから期待値を計算し直すのではなく、固定の期待値と比較する)。

評価する2項目:
- 回帰結果(男性): 出力シートが見つかり、主要な数値(決定係数・係数・切片・有意Fなど)が模範解答と一致しているか。
  - シート内の数値どうしの関係(変動の合計・分散比(F)・t値・決定係数の式など)が崩れている場合は、
    「出力後に数値を書き換えた」可能性が高いとみなし「できていない」(C5_INCONSISTENT)。
  - 関係は保たれているのに模範解答の数値とだけずれている場合は、「別の範囲・データを参照した」可能性とみなし、
    同じく「できていない」(C5_WRONG_VALUE)。
  - 数値はすべて一致しているが、説明変数の行見出しが「年齢」でなく「X 値 1」のような汎用名になっている場合
    (入力範囲にラベルの行を含めたのに「ラベル」にチェックを入れ忘れた)は、「不十分」(C5_NO_LABEL)のみとする。
- 考察: 模範解答の考察が押さえている要点(決定係数・有意性への言及、年齢の係数の解釈、女性(授業で提示済み)との
  比較、男女の給与差の拡大)にいくつ触れているか。

評価: 2項目とも「できている」でS、どちらか一方が「不十分」でA、両方「不十分」でB。
回帰結果の数値そのものが間違っている場合(データ・範囲の選択ミス、または書き換えの疑い)は、
考察の出来にかかわらずC(考察もできていなければD)。
結果シートが見つからない場合は自動採点できないため評価せず(評価外)、教員の確認に回す。
"""
import re
import unicodedata
from openpyxl import load_workbook

EXPECTED = {
    "女性": {"intercept": 2652.4828888888874, "slope": 54.95966666666669, "r2": 0.7231987529587757},
    "男性": {"intercept": 1819.2766666666648, "slope": 106.77833333333336, "r2": 0.6651017388737667},
}
TOL_REL = 1e-5     # 模範解答との相対誤差の許容(同じ配布データなら本来ほぼ完全一致するはず)


def register(api):
    LABELS, COMMENTS, nl = api.LABELS, api.COMMENTS, api.norm_label
    LABELS.update({
        "C5_NO_SHEET": "男性の回帰分析の結果シートが見つからない",
        "C5_WRONG_VALUE": "回帰結果の数値が模範解答と異なる(別のデータ・範囲を参照した可能性)",
        "C5_INCONSISTENT": "回帰結果の数値どうしの関係が崩れている(数値を書き換えた可能性)",
        "C5_NO_LABEL": "説明変数の見出しが「年齢」になっていない(範囲にラベルを含めたのに「ラベル」にチェックを入れていない)",
        "C5_NO_ESSAY": "考察がない",
        "C5_SHORT_ESSAY": "考察が短い",
        "C5_ESSAY_R2": "考察で決定係数・有意性に触れていない",
        "C5_ESSAY_COEF": "考察で年齢の係数(1歳あたりの増加額)の解釈に触れていない",
        "C5_ESSAY_COMPARE": "考察で女性(授業で提示済み)との比較に触れていない",
        "C5_ESSAY_GAP": "考察で年齢による男女の係数差(給与の伸び方の違い)に触れていない",
    })
    COMMENTS.update({
        "C5_NO_SHEET": "男性の回帰分析の結果シートが見つかりませんでした。「データ分析」→「回帰分析」を行い、新しいシートに出力しましょう。",
        "C5_WRONG_VALUE": "男性の回帰結果の分析結果が正しくありません。配布されたデータが間違っているか、変数(範囲)の選択方法が間違っているか、どちらかの可能性があります。",
        "C5_INCONSISTENT": "男性の回帰結果の数値を直接書き換えていませんか。「データ分析」→「回帰分析」の出力をそのまま使いましょう。",
        "C5_NO_LABEL": "男性の表で、説明変数の行が「年齢」ではなく「X 値 1」のようになっています。入力範囲に見出し(「年齢」)を含めたら、「ラベル」にもチェックを入れて実行しましょう(数値自体は正しく計算されています)。",
        "C5_NO_ESSAY": "考察が書かれていません。回帰分析の結果から読み取れることを、テキストボックスにまとめましょう。",
        "C5_SHORT_ESSAY": "考察をもう少し詳しく書いてみましょう。",
        "C5_ESSAY_R2": "決定係数や有意F・P値から、回帰式にどの程度説明力があるかに触れましょう。",
        "C5_ESSAY_COEF": "年齢の係数の値から、年齢が1歳上がると年収がどのくらい増えるかを読み取りましょう。",
        "C5_ESSAY_COMPARE": "授業で示した女性の結果と比較し、どちらの方が年齢による説明力が強い(弱い)かに触れましょう。",
        "C5_ESSAY_GAP": "男女の係数(年齢による増加額)を比較し、どちらがどれくらい大きいかに触れましょう。",
    })

    def num(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def find_all_anchors(ws):
        """「回帰統計」に相当するアンカーセルを(行, 列)ですべて探す。「回帰分析の統計量」の
        ような表記ゆれにも対応するため、「回帰」と「統計」を両方含むセルを探す(列は固定しない。
        データ表と同じシートに結果を出力した場合、データ表の列数ぶん右にずれて出力される
        ことがあるため)。1シートに男女両方のブロックを同じ行の異なる列へ出力しているケースにも
        対応できるよう、シート全体を一度に走査してすべての該当セルを返す。"""
        anchors = []
        for row in ws.iter_rows():
            for c in row:
                v = nl(c.value)
                if v and "回帰" in v and "統計" in v:
                    anchors.append((c.row, c.column))
        return anchors

    def find(ws, label, col, min_row=1, max_row=None):
        """指定した列で、正規化して一致するセルの行番号を探す(なければNone)。"""
        target = nl(label)
        for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=col, max_col=col):
            for c in row:
                if nl(c.value) == target:
                    return c.row
        return None

    def val(ws, row, col):
        return ws.cell(row, col).value if row else None

    def parse_block(ws, anchor_row, anchor_col):
        """アンカー位置から回帰分析の出力ブロックの主要な数値を読む。ラベルの列はアンカーと
        同じ列、数値はそこから一定の相対位置にあるという前提で読む(アンカーが見つかった後、
        そこから一定範囲内だけを対象にすることで、データ表側の紛らわしい見出しを誤って
        拾わないようにもしている)。必要な項目がそろわなければNone(このブロックは対象外)。"""
        lo, hi, col = anchor_row, anchor_row + 40, anchor_col
        r_r, r_r2, r_adj = find(ws, "重相関R", col, lo, hi), find(ws, "重決定R2", col, lo, hi), find(ws, "補正R2", col, lo, hi)
        r_se, r_n = find(ws, "標準誤差", col, lo, hi), find(ws, "観測数", col, lo, hi)
        r_reg, r_res, r_tot = find(ws, "回帰", col, lo, hi), find(ws, "残差", col, lo, hi), find(ws, "合計", col, lo, hi)
        r_sec = find(ws, "切片", col, lo, hi)
        if not all([r_r, r_r2, r_adj, r_se, r_n, r_reg, r_res, r_tot, r_sec]):
            return None
        slope_row = r_sec + 1
        return dict(
            r=val(ws, r_r, col + 1), r2=val(ws, r_r2, col + 1), adjr2=val(ws, r_adj, col + 1),
            se=val(ws, r_se, col + 1), n=val(ws, r_n, col + 1),
            ss_reg=val(ws, r_reg, col + 2), ss_res=val(ws, r_res, col + 2), ss_tot=val(ws, r_tot, col + 2),
            ms_reg=val(ws, r_reg, col + 3), ms_res=val(ws, r_res, col + 3), f=val(ws, r_reg, col + 4),
            b0=val(ws, r_sec, col + 1), se0=val(ws, r_sec, col + 2), t0=val(ws, r_sec, col + 3),
            b1=val(ws, slope_row, col + 1), se1=val(ws, slope_row, col + 2), t1=val(ws, slope_row, col + 3),
            label=nl(val(ws, slope_row, col)),
        )

    def consistent(d):
        """シート内の数値どうしの関係が、本物のExcel回帰出力として成り立っているか(書き換えられていないか)。"""
        try:
            n = d["n"]
            if not num(n) or n < 3:
                return False
            df_res = n - 2

            def close(a, b, tol=1e-4):
                return abs(a - b) <= tol * max(abs(b), 1)

            checks = [
                close(d["ss_reg"] + d["ss_res"], d["ss_tot"]),
                close(d["ms_reg"], d["ss_reg"]),                       # 回帰の自由度は常に1
                close(d["ms_res"], d["ss_res"] / df_res),
                close(d["f"], d["ms_reg"] / d["ms_res"]),
                close(d["r2"], d["ss_reg"] / d["ss_tot"], 1e-6),
                close(d["r"], d["r2"] ** 0.5, 1e-6),
                close(d["adjr2"], 1 - (1 - d["r2"]) * (n - 1) / (n - 2), 1e-6),
                close(d["se"], d["ms_res"] ** 0.5),
                close(d["t0"], d["b0"] / d["se0"]),
                close(d["t1"], d["b1"] / d["se1"]),
            ]
            return all(checks)
        except Exception:
            return False

    def close_to_expected(a, b):
        return num(a) and num(b) and abs(a - b) <= TOL_REL * max(abs(b), 1e-9)

    def find_blocks(wb):
        """ワークブック全体から回帰分析の出力ブロックをすべて探す。1シートに男女両方の
        ブロックが含まれる場合や、同じシートに生データと回帰分析結果が同居している場合にも
        対応するため、シートごとにすべてのアンカーを探してから、それぞれを解析する。"""
        blocks = []
        for ws in wb.worksheets:
            for r, c in find_all_anchors(ws):
                d = parse_block(ws, r, c)
                if d:
                    blocks.append((ws, r, d))
        return blocks

    def block_gender(ws, anchor_row):
        """このブロックが男性・女性どちらの分析か、明確な手がかりがあれば判定する
        (手がかりがなければNone。係数の近さによる推測はここでは行わない。
        学生が参照したデータや範囲自体が間違っているケースを検出したいので、
        その間違ったデータから計算された係数を「模範解答に近いか」で判定に使うと、
        本来検出したいはずのケースをかえって取りこぼしてしまうため)。
        1) アンカーの少し上に「概要(男性の年間給与:回帰分析結果)」のような性別の手がかりが
           ないか探す(1シートに男女両方を出力したケースに対応)
        2) シート名に含まれていないか"""
        for r in range(max(1, anchor_row - 6), anchor_row):
            for c in ws[r]:
                v = nl(c.value)
                if not v:
                    continue
                if "男性" in v and "女性" not in v:
                    return "男性"
                if "女性" in v and "男性" not in v:
                    return "女性"
        if "男性" in ws.title and "女性" not in ws.title:
            return "男性"
        if "女性" in ws.title and "男性" not in ws.title:
            return "女性"
        return None

    def find_male_block(wb):
        """提出が必要なのは男性のブロックのみ(女性は授業で提示済みなので、あっても無視する)。"""
        blocks = find_blocks(wb)
        if not blocks:
            return None
        tagged = [[block_gender(ws, r), d] for ws, r, d in blocks]

        # 性別の手がかり(近傍の見出し・シート名)が見つからなかったブロックがちょうど2つ
        # なら、係数(年齢による増加額)が大きい方を男性とみなす。配布データでは年齢による
        # 賃金の伸びは男性の方が大きいため、この大小関係は学生が使ったデータや範囲が
        # 間違っている場合でも(両方の分析に同じ間違いが及ぶので)比較的保たれやすい。
        # 模範解答の数値との近さ"だけ"で判定すると、まさにデータ自体を間違えている
        # 学生の提出を誤って除外してしまう(本来検出したいはずのケースを取りこぼす)。
        undecided = [t for t in tagged if t[0] is None]
        if len(undecided) == 2 and all(num(t[1]["b1"]) for t in undecided):
            undecided.sort(key=lambda t: t[1]["b1"], reverse=True)
            undecided[0][0] = "男性"
            undecided[1][0] = "女性"

        males = [d for g, d in tagged if g == "男性"]
        if males:
            return males[0]
        non_female = [d for g, d in tagged if g != "女性"]
        if len(non_female) == 1:
            return non_female[0]
        if non_female:
            return min(non_female, key=lambda d: abs(d["b1"] - EXPECTED["男性"]["slope"]) if num(d["b1"]) else 1e18)
        return None

    @api.checker(5)
    def check5(path, ref):
        wb = load_workbook(path)
        d = find_male_block(wb)
        iss = []
        if not d:
            reg_state = "NOTFOUND"; iss.append("C5_NO_SHEET")
        else:
            exp = EXPECTED["男性"]
            ok_consistent = consistent(d)
            ok_values = (close_to_expected(d["r2"], exp["r2"]) and close_to_expected(d["b1"], exp["slope"])
                         and close_to_expected(d["b0"], exp["intercept"]))
            if not ok_consistent:
                reg_state = "NG"; iss.append("C5_INCONSISTENT")
            elif not ok_values:
                reg_state = "NG"; iss.append("C5_WRONG_VALUE")
            elif re.fullmatch(r"X値\d+", d["label"] or ""):
                reg_state = "HALF"; iss.append("C5_NO_LABEL")
            else:
                reg_state = "OK"

        # ── 考察
        text = api.textboxes(path)
        # 全角数字(例:「R２」)などがそのままだと正規表現に掛からないため、内容チェックは
        # NFKC正規化したテキストに対して行う(文字数カウントは従来通りnl()を使う)。
        text_n = unicodedata.normalize("NFKC", text)
        n_es = len(nl(text))
        ess = []
        if n_es < 10:
            essay_state = "NG"; ess.append("C5_NO_ESSAY")
        else:
            lack = []
            if n_es < 150:
                lack.append("C5_SHORT_ESSAY")
            if not re.search(r"決定係数|R\s*2|有意", text_n):
                lack.append("C5_ESSAY_R2")
            # 「年齢が1歳上がると◯円増加する」のような言い方だけでなく、「57歳と62歳の差額は
            # 約259万円」のように具体的な年齢どうしの年収差で係数の大きさを説明する言い方も認める。
            coef_direct = re.search(r"(歳|年齢)[^。]{0,15}(増える|上がる|増加|高くなる)[^。]{0,20}(増加|増える|円)", text_n)
            coef_gap = re.search(r"\d+歳[^。]{0,10}\d+歳[^。]{0,15}差額?[^。]{0,10}(万)?円", text_n)
            if not (coef_direct or coef_gap):
                lack.append("C5_ESSAY_COEF")
            if not re.search(r"女性", text_n):
                lack.append("C5_ESSAY_COMPARE")
            # 「傾きの差が年齢とともに格差を拡大させる」という論理立ては授業で説明していないため、
            # 男女の係数(伸び方)の大きさを比較している記述があれば足りるとする
            # (「拡大/広がる」という明示的な結論までは求めない)。
            if not re.search(r"(男性|女性)[^。]{0,20}(女性|男性)[^。]{0,10}(倍|多|大き|少な)", text_n):
                lack.append("C5_ESSAY_GAP")
            essay_state = "HALF" if lack else "OK"
            ess += lack
        iss += ess

        # 回帰結果の数値そのものが間違っている場合(データ・範囲の選択ミス、または書き換えの
        # 疑い)は、「考察」の出来にかかわらず回帰分析自体が成立していないことになるため、
        # 通常のNG(B評価)より重いC評価とする(考察もできていなければさらにD)。
        # シートが見つからない場合は自動採点できないため、評価せず(評価外)教員の確認に回す。
        if reg_state == "NOTFOUND":
            grade = "評価外"
        elif reg_state == "NG":
            grade = "D" if essay_state == "NG" else "C"
        else:
            st = [reg_state, essay_state]
            if st.count("NG") >= 1:
                grade = "B"
            elif st.count("HALF") == 2:
                grade = "B"
            elif st.count("HALF") == 1:
                grade = "A"
            else:
                grade = "S"
        J = {"OK": "できている", "HALF": "不十分", "NG": "できていない", "NOTFOUND": "シートが見つからない"}
        return grade, iss, {"回帰結果(男性)": J[reg_state], "考察": J[essay_state], "考察文字数": n_es}
