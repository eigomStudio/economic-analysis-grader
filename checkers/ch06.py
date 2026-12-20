"""第6章 章末課題(都道府県別データを用いた、高齢者医療費の重回帰分析)のチェッカー。
説明変数4つ(人口10万人当たり病床数・介護サービス受給者1人当たり費用額・健診受診率・
高齢者(70歳以上)就業率)による重回帰分析(Excelの「データ分析」→「回帰分析」の出力)を、
主要な数値で模範解答と照合する(配布データは全員共通のため、ch02〜04のように学生自身の
データから期待値を計算し直すのではなく、固定の期待値と比較する)。

評価する2項目:
- 回帰結果: 出力シートが見つかり、主要な数値(決定係数・各係数・切片・有意Fなど)が
  模範解答と一致しているか。
  - シート内の数値どうしの関係(変動の合計・分散比(F)・t値・決定係数の式など。説明変数の
    数に応じて自由度を一般化して判定)が崩れている場合は「出力後に数値を書き換えた」可能性と
    みなし「できていない」(C6_INCONSISTENT)。
  - 関係は保たれているのに模範解答の数値とだけずれている場合(別のデータ・範囲を参照した、
    説明変数が足りない/多い、など)は「できていない」(C6_WRONG_VALUE)。
  - 数値はすべて一致しているが、説明変数の行見出しが「X 値 1」のような汎用名になっている
    場合(入力範囲にラベルの行を含めたのに「ラベル」にチェックを入れ忘れた)は「不十分」のみ
    とする(C6_NO_LABEL)。
  - データと回帰分析結果を同じシートに出力している学生、見出しの表記ゆれ(「回帰分析の統計量」
    等)にも対応する(第5章と同じ、列位置に依存しない検出方式)。
- 考察: 模範解答の考察が押さえている要点(全体の当てはまり、各説明変数の符号・有意性の解釈)に
  触れているか。クロスセクション分析の限界への言及・条件付き書式(P値の色分け)の再現は、
  教科書本文にはないが授業で説明している発展的な内容のため、必須にはせず「加点」として扱う
  (本来なら不足と判定される項目を、加点1つにつき1つ分だけ免除する)。

評価: 2項目とも「できている」でS、どちらか一方が「不十分」でA、両方「不十分」でB。
考察は、必須項目(文字数・全体の当てはまり・符号の解釈)のうち2つ以上欠けている場合は
(文章量があっても)「できていない」とみなし、回帰結果が問題なくてもBとする(1つだけの
不足は「不十分」でA)。
回帰結果の数値そのものが間違っている場合(データ・範囲の選択ミス、または書き換えの疑い)は、
考察の出来にかかわらずC(考察もできていなければD)。
結果シートが見つからない場合は自動採点できないため評価せず(評価外)、教員の確認に回す。
"""
import re
import unicodedata
from openpyxl import load_workbook

EXPECTED = {
    "n": 47,
    "intercept": 1183502.5261581594,
    "r2": 0.6717479582557974,
    "adjr2": 0.6404858590420638,
    "vars": [
        {"key": "病床", "coef": 102.45219529843388},
        {"key": "介護", "coef": 2967.0243039951747},
        {"key": "健診", "coef": -12361.141042316734},
        {"key": "就業", "coef": -14314.691364755772},
    ],
}
TOL_REL = 1e-4     # 模範解答との相対誤差の許容(同じ配布データなら本来ほぼ完全一致するはず)


def register(api):
    LABELS, COMMENTS, nl = api.LABELS, api.COMMENTS, api.norm_label
    LABELS.update({
        "C6_NO_SHEET": "回帰分析の結果シートが見つからない",
        "C6_WRONG_VALUE": "回帰結果の数値が正しくない(別のデータ・範囲を参照した、説明変数が違う、などの可能性)",
        "C6_INCONSISTENT": "回帰結果の数値どうしの関係が崩れている(数値を書き換えた可能性)",
        "C6_NO_LABEL": "説明変数の見出しが「X 値 1」のような汎用名になっている(ラベルのチェック忘れ)",
        "C6_NO_ESSAY": "考察がない",
        "C6_SHORT_ESSAY": "考察が短い",
        "C6_ESSAY_FIT": "考察で回帰式全体の当てはまり(決定係数・有意Fなど)に触れていない",
        "C6_ESSAY_SIGNS": "考察で説明変数の符号・有意性の解釈に触れていない(複数の変数について)",
        "C6_BONUS_CROSSSECTION": "(加点)クロスセクション分析の限界に言及している",
        "C6_BONUS_CONDFORMAT": "(加点)P値に応じた条件付き書式を再現している",
    })
    COMMENTS.update({
        "C6_NO_SHEET": "回帰分析の結果シートが見つかりませんでした。「データ分析」→「回帰分析」を行い、新しいシートに出力しましょう。",
        "C6_WRONG_VALUE": "回帰分析の結果が正しくありません。配布されたデータが間違っているか、説明変数(入力範囲)の選択方法が間違っているか、どちらかの可能性があります。",
        "C6_INCONSISTENT": "回帰結果の数値を直接書き換えていませんか。「データ分析」→「回帰分析」の出力をそのまま使いましょう。",
        "C6_NO_LABEL": "表で、説明変数の行が「X 値 1」のようになっています。入力範囲に見出しを含めたら、「ラベル」にもチェックを入れて実行しましょう(数値自体は正しく計算されています)。",
        "C6_NO_ESSAY": "考察が書かれていません。回帰分析の結果から読み取れることを、テキストボックスにまとめましょう。",
        "C6_SHORT_ESSAY": "考察をもう少し詳しく書いてみましょう。",
        "C6_ESSAY_FIT": "決定係数や有意Fから、回帰式全体にどの程度説明力があるかに触れましょう。",
        "C6_ESSAY_SIGNS": "各説明変数の係数の符号(プラス・マイナス)が何を意味するか、複数の変数について解釈しましょう。",
    })

    def num(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def find_all_anchors(ws):
        """「回帰統計」に相当するアンカーセルを(行, 列)ですべて探す。表記ゆれ(「回帰分析の
        統計量」等)にも対応するため、「回帰」と「統計」を両方含むセルを探す(列は固定しない)。"""
        anchors = []
        for row in ws.iter_rows():
            for c in row:
                v = nl(c.value)
                if v and "回帰" in v and "統計" in v:
                    anchors.append((c.row, c.column))
        return anchors

    def find(ws, label, col, min_row=1, max_row=None):
        target = nl(label)
        for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=col, max_col=col):
            for c in row:
                if nl(c.value) == target:
                    return c.row
        return None

    def val(ws, row, col):
        return ws.cell(row, col).value if row else None

    def parse_block(ws, anchor_row, anchor_col):
        """アンカー位置から回帰分析の出力ブロックを読む。説明変数の数は固定せず、「切片」の次の
        行から、A列(ラベル列)が空になるまで読み進めて動的に求める(学生が変数を増減させている
        ケースも、まず数値どうしの整合性で判定できるようにするため)。"""
        lo, hi, col = anchor_row, anchor_row + 60, anchor_col
        r_r, r_r2, r_adj = find(ws, "重相関R", col, lo, hi), find(ws, "重決定R2", col, lo, hi), find(ws, "補正R2", col, lo, hi)
        r_se, r_n = find(ws, "標準誤差", col, lo, hi), find(ws, "観測数", col, lo, hi)
        r_reg, r_res, r_tot = find(ws, "回帰", col, lo, hi), find(ws, "残差", col, lo, hi), find(ws, "合計", col, lo, hi)
        r_sec = find(ws, "切片", col, lo, hi)
        if not all([r_r, r_r2, r_adj, r_se, r_n, r_reg, r_res, r_tot, r_sec]):
            return None
        rows = []
        r = r_sec
        while True:
            lbl = val(ws, r, col)
            b = val(ws, r, col + 1)
            if lbl is None or not num(b):
                break
            rows.append(dict(row=r, label=nl(lbl), b=b, se=val(ws, r, col + 2), t=val(ws, r, col + 3)))
            r += 1
        if len(rows) < 2:        # 切片 + 説明変数1つ以上は必要
            return None
        return dict(
            r=val(ws, r_r, col + 1), r2=val(ws, r_r2, col + 1), adjr2=val(ws, r_adj, col + 1),
            se=val(ws, r_se, col + 1), n=val(ws, r_n, col + 1),
            ss_reg=val(ws, r_reg, col + 2), ss_res=val(ws, r_res, col + 2), ss_tot=val(ws, r_tot, col + 2),
            ms_reg=val(ws, r_reg, col + 3), ms_res=val(ws, r_res, col + 3), f=val(ws, r_reg, col + 4),
            intercept=rows[0], coefs=rows[1:],
        )

    def find_blocks(wb):
        blocks = []
        for ws in wb.worksheets:
            for r, c in find_all_anchors(ws):
                d = parse_block(ws, r, c)
                if d:
                    blocks.append(d)
        return blocks

    def find_block(wb):
        """複数ブロックが見つかった場合(生データと同居させている等)は、説明変数の数が
        模範解答(4個)に近いものを優先する。"""
        blocks = find_blocks(wb)
        if not blocks:
            return None
        if len(blocks) == 1:
            return blocks[0]
        k_exp = len(EXPECTED["vars"])
        return min(blocks, key=lambda d: abs(len(d["coefs"]) - k_exp))

    def consistent(d):
        """シート内の数値どうしの関係が、本物のExcel回帰出力として成り立っているか
        (説明変数の数 k は実際に見つかった行数から一般化して判定する)。"""
        try:
            n = d["n"]
            k = len(d["coefs"])
            if not num(n) or n < k + 2:
                return False
            df_reg, df_res = k, n - k - 1

            def close(a, b, tol=1e-3):
                return num(a) and num(b) and abs(a - b) <= tol * max(abs(b), 1)

            checks = [
                close(d["ss_reg"] + d["ss_res"], d["ss_tot"]),
                close(d["ms_reg"], d["ss_reg"] / df_reg),
                close(d["ms_res"], d["ss_res"] / df_res),
                close(d["f"], d["ms_reg"] / d["ms_res"]),
                close(d["r2"], d["ss_reg"] / d["ss_tot"], 1e-5),
                close(d["r"], d["r2"] ** 0.5, 1e-5),
                close(d["adjr2"], 1 - (1 - d["r2"]) * (n - 1) / (n - k - 1), 1e-5),
                close(d["se"], d["ms_res"] ** 0.5),
                close(d["intercept"]["t"], d["intercept"]["b"] / d["intercept"]["se"]),
            ]
            for c in d["coefs"]:
                checks.append(close(c["t"], c["b"] / c["se"]) if num(c["se"]) and c["se"] else False)
            return all(checks)
        except Exception:
            return False

    def close_to_expected(a, b, tol=TOL_REL):
        return num(a) and num(b) and abs(a - b) <= tol * max(abs(b), 1e-9)

    def match_vars(d):
        """見つかった説明変数の行を、模範解答の4変数(キーワードで判定)に対応付ける。
        ラベルのチェック忘れ(「X 値 1」等の汎用名)でキーワード一致しない行が出ることがあるため、
        キーワードで一致しなかった行・変数が残っていて、かつ残り同士の数が一致する場合は、
        Excelの出力順(入力範囲の列順)が保たれていることを利用して、残りを順番通りに対応付ける
        (そうしないと、ラベルのチェック忘れが「数値が違う」と誤判定されてしまうため)。"""
        matched = {}
        used_rows = set()
        for exp in EXPECTED["vars"]:
            hit = next((c for c in d["coefs"] if exp["key"] in c["label"] and id(c) not in used_rows), None)
            matched[exp["key"]] = hit
            if hit:
                used_rows.add(id(hit))
        remaining_keys = [exp["key"] for exp in EXPECTED["vars"] if matched[exp["key"]] is None]
        remaining_rows = [c for c in d["coefs"] if id(c) not in used_rows]
        if remaining_keys and len(remaining_keys) == len(remaining_rows):
            for key, row in zip(remaining_keys, remaining_rows):
                matched[key] = row
        return matched

    @api.checker(6)
    def check6(path, ref):
        wb = load_workbook(path)
        d = find_block(wb)
        iss = []
        if not d:
            reg_state = "NOTFOUND"; iss.append("C6_NO_SHEET")
        else:
            matched = match_vars(d)
            ok_consistent = consistent(d)
            ok_count = len(d["coefs"]) == len(EXPECTED["vars"]) and all(matched.values())
            ok_values = (
                ok_count
                and close_to_expected(d["r2"], EXPECTED["r2"])
                and close_to_expected(d["intercept"]["b"], EXPECTED["intercept"])
                and all(close_to_expected(matched[exp["key"]]["b"], exp["coef"]) for exp in EXPECTED["vars"])
            )
            if not ok_consistent:
                reg_state = "NG"; iss.append("C6_INCONSISTENT")
            elif not ok_values:
                reg_state = "NG"; iss.append("C6_WRONG_VALUE")
            elif any(re.fullmatch(r"X値\d+", c["label"] or "") for c in d["coefs"]):
                reg_state = "HALF"; iss.append("C6_NO_LABEL")
            else:
                reg_state = "OK"

        # ── 考察
        text = api.textboxes(path)
        text_n = unicodedata.normalize("NFKC", text)
        n_es = len(nl(text))
        ess, bonus = [], []
        if n_es < 10:
            essay_state = "NG"; ess.append("C6_NO_ESSAY")
        else:
            lack = []
            if n_es < 200:
                lack.append("C6_SHORT_ESSAY")
            if not re.search(r"決定係数|R\s*2|有意", text_n):
                lack.append("C6_ESSAY_FIT")
            sign_hits = sum(1 for kw in ("病床", "介護", "健診", "就業") if kw in text_n)
            if sign_hits < 2:
                lack.append("C6_ESSAY_SIGNS")

            # 加点(必須ではない): クロスセクション分析の限界への言及、条件付き書式の再現。
            # どちらも教科書本文にはなく授業で補足した発展的内容のため、できていなくても
            # 原則の不足項目(lack)にはせず、あれば不足を1つ分だけ免除する形で加点する。
            if re.search(r"クロスセクション", text_n):
                bonus.append("C6_BONUS_CROSSSECTION")
            if has_pvalue_conditional_format(wb):
                bonus.append("C6_BONUS_CONDFORMAT")
            for _ in range(len(bonus)):
                if lack:
                    lack.pop(0)
            essay_state = "NG" if len(lack) >= 2 else ("HALF" if lack else "OK")
            ess += lack
        iss += ess + bonus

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
        return grade, iss, {"回帰結果": J[reg_state], "考察": J[essay_state], "考察文字数": n_es}


def has_pvalue_conditional_format(wb):
    """P値の列を対象にした条件付き書式(数値の大小による色分けなど)が設定されているか。
    どのシート・列かは学生ごとに違うため、「expression型のルールで、P値が入っている可能性が
    高い列(係数表の中のどこか)を参照し、0.01/0.05/0.1 のような有意水準の値と比較している」
    という緩い条件で判定する(教科書にはない発展的な内容の、あくまで加点用の軽い確認のため)。"""
    import re as _re
    thresholds = {"0.01", "0.05", "0.1", "0.1", "1%", "5%", "10%"}
    for ws in wb.worksheets:
        try:
            cfs = ws.conditional_formatting
        except Exception:
            continue
        for cf in cfs:
            for rule in getattr(cf, "rules", []):
                formulas = " ".join(str(f) for f in (rule.formula or []))
                if _re.search(r"0\.0?1\b|0\.0?5\b|0\.1\b", formulas):
                    return True
    return False
