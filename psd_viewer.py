#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
psd_viewer.py
================
PSD解析出力xlsx（CO2 PSD形式／BELMaster形式。BELMasterはCO2・N2どちらの出力にも対応）
をアップロードして読み込み、グラフ表示するStreamlitアプリ。
GitHub等で公開してオンライン利用することを想定し、ローカルフォルダの参照は行わない
（アップロードされたファイルのみを扱う）。

対応形式（読み込みのみ。因子計算は行わない）:

  (a) CO2 PSD出力xlsx（"PSD"シートを持つ形式。列名から自動でヘッダー行を検出）
  (b) BELMaster出力xlsx（メタ情報ブロック＋ "No / W/nm / dVp/dW ..." の見出し行を
      持つテーブルが1シートに縦に並ぶ形式。CO2・N2どちらの出力もこの形式になりうる）
  (c) 上記に当てはまらないxlsx（フォールバックとして、最初にほぼ全列が
      文字列のヘッダーらしき行を探して読み込む。うまく読めない場合は
      画面に警告を出す）
  (d) タブ／カンマ／セミコロン区切りのテキスト表（.tsv/.txt/.csv。1行目がヘッダー、
      2列以上の数値表であれば列名は問わない）

注意：Streamlitをimportすると内部でPlotlyの既定テンプレートが"streamlit"用の
配色なしテンプレートに切り替わる。これはkaleidoでの静止画書き出しにも影響する
（画面上のインタラクティブ表示とは別経路のため、書き出し画像だけモノクロになる）。
このため本ファイルでは各トレースに明示的な色を割り当て、レイアウトにも
明示的にtemplate="plotly_white"を指定している。

吸着質（CO2/N2/その他）はファイル内のメタ情報から自動判定し、判定結果ごとに
グラフをまとめて表示する（自動判定は選択欄で修正可能）。X軸・Y軸の選択、
横軸の表示範囲はグラフ（吸着質グループ）単位で設定する。

起動:
    streamlit run psd_viewer.py
"""

import math
from pathlib import Path

import pandas as pd
import streamlit as st
import plotly.graph_objects as go

HEADER_SCAN_ROWS = 60

# CO2 "PSD"シートの列名判定に使うキーワード（小文字化して部分一致）
CO2_HEADER_HINTS = ["w_ini", "pore width", "dv/dw", "kernel pore size"]

ADSORBATE_OPTIONS = ["CO2", "N2", "その他"]

X_HINTS = ["w/nm", "pore width, w =", "w_ini", "w[nm]", "pore size", "w "]
Y_HINTS = ["dv/dw", "dvp/dw", "dap/dw", "distribution intensity", "psd"]

TEXT_EXTS = (".tsv", ".txt", ".csv")

# Plotlyの既定カラーサイクル（qualitative "Plotly"パレット）。streamlitの
# 既定テンプレート上書きに影響されないよう、各トレースにこの色を明示的に割り当てる。
TRACE_COLORS = [
    "#636EFA", "#EF553B", "#00CC96", "#AB63FA", "#FFA15A",
    "#19D3F3", "#FF6692", "#B6E880", "#FF97FF", "#FECB52",
]


# ---------------------------------------------------------------- 読み込み
def _read_workbook(file_like):
    """openpyxlでワークブックを開く。file_likeはパスまたはBytesIO。"""
    import openpyxl
    return openpyxl.load_workbook(file_like, data_only=True, read_only=True)


def _sheet_to_rows(ws, max_row=None):
    rows = []
    for r in ws.iter_rows(min_row=1, max_row=max_row, values_only=True):
        rows.append(list(r))
    return rows


def _find_header_row(rows, hints, scan_rows=HEADER_SCAN_ROWS):
    """rows（リストのリスト）の先頭scan_rows行から、hintsのいずれかを含む行を探す。"""
    for i, row in enumerate(rows[:scan_rows]):
        joined = " ".join(str(c) for c in row if c is not None).lower()
        if any(h in joined for h in hints):
            return i
    return None


def _find_belmaster_header_row(rows, scan_rows=HEADER_SCAN_ROWS):
    for i, row in enumerate(rows[:scan_rows]):
        cells = [str(c).strip().lower() for c in row[:2] if c is not None]
        if len(cells) >= 2 and cells[0] == "no" and "w/nm" in cells[1]:
            return i
    return None


def _rows_to_df(rows, header_idx):
    header = [str(c).strip() if c is not None else f"col{i}" for i, c in enumerate(rows[header_idx])]
    # 重複列名に連番を振る
    seen = {}
    clean_header = []
    for h in header:
        if h in seen:
            seen[h] += 1
            clean_header.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0
            clean_header.append(h)
    data = rows[header_idx + 1:]
    df = pd.DataFrame(data, columns=clean_header)
    # 全列Noneの行を除去
    df = df.dropna(how="all")
    # 数値化できる列は数値化（変換できない列は文字列のまま残す）
    for c in df.columns:
        converted = pd.to_numeric(df[c], errors="coerce")
        if converted.notna().sum() >= df[c].notna().sum() * 0.5:
            df[c] = converted
    return df


def _guess_adsorbate(meta, filename=None):
    raw = meta.get("adsorbate") or meta.get("Adsorptive") or meta.get("Adsorbate")
    if raw:
        raw_u = str(raw).upper()
        if "CO2" in raw_u:
            return "CO2"
        if "N2" in raw_u:
            return "N2"
    # メタ情報から判定できない場合はファイル名から推測（テキスト表はメタ情報を持たないため）
    if filename:
        name_u = str(filename).upper()
        if "CO2" in name_u:
            return "CO2"
        if "N2" in name_u:
            return "N2"
    return "その他"


def _sniff_delimiter(sample_line):
    counts = {d: sample_line.count(d) for d in ("\t", ",", ";")}
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else "\t"


def load_text_table(file_like, filename):
    """タブ／カンマ／セミコロン区切りのテキスト表（.tsv/.txt/.csv）を読み込む。"""
    raw = file_like.read()
    text = raw.decode("utf-8-sig", errors="replace") if isinstance(raw, bytes) else raw
    lines = text.splitlines()
    if not lines:
        return {
            "label": filename, "df": None, "fmt": "テキスト表", "warning": "空のファイルです",
            "meta": {}, "adsorbate_guess": "その他",
        }
    delim = _sniff_delimiter(lines[0])
    import io as _io
    try:
        df = pd.read_csv(_io.StringIO(text), sep=delim, engine="python")
    except Exception as e:
        return {
            "label": filename, "df": None, "fmt": "テキスト表", "warning": f"読み込み失敗: {e}",
            "meta": {}, "adsorbate_guess": "その他",
        }
    df = df.dropna(how="all")
    df = df.loc[:, [c for c in df.columns if not str(c).startswith("Unnamed:")]]
    for c in df.columns:
        converted = pd.to_numeric(df[c], errors="coerce")
        if converted.notna().sum() >= df[c].notna().sum() * 0.5:
            df[c] = converted
    return {
        "label": filename, "df": df, "fmt": "テキスト表", "warning": None,
        "meta": {}, "adsorbate_guess": _guess_adsorbate({}, filename),
    }


def load_file(file_like, filename):
    """xlsx／tsv／txt／csvを読み込み、
    {'label','df','fmt','warning','meta','adsorbate_guess'} を返す。

    'fmt' は解析方式（CO2シート / BELMaster / テキスト表 / フォールバック）を表し、
    吸着質（CO2・N2）とは独立。BELMaster形式はCO2・N2どちらの出力もありうるため、
    形式判定では吸着質を区別しない。
    """
    if str(filename).lower().endswith(TEXT_EXTS):
        return load_text_table(file_like, filename)

    warning = None
    meta = {}
    try:
        wb = _read_workbook(file_like)
    except Exception as e:
        return {
            "label": filename, "df": None, "fmt": "error", "warning": f"読み込み失敗: {e}",
            "meta": {}, "adsorbate_guess": "その他",
        }

    # --- (a) CO2 PSDシート形式 ---
    if "PSD" in wb.sheetnames:
        ws = wb["PSD"]
        rows = _sheet_to_rows(ws)
        header_idx = _find_header_row(rows, CO2_HEADER_HINTS)
        if header_idx is None:
            header_idx = 0
            warning = "PSDシートの見出し行を自動検出できなかったため先頭行をヘッダーとして扱いました"
        df = _rows_to_df(rows, header_idx)
        if "Conditions" in wb.sheetnames:
            cws = wb["Conditions"]
            for r in cws.iter_rows(min_row=1, max_row=cws.max_row, values_only=True):
                if r and r[0] == "Sample":
                    meta["sample"] = r[1]
                if r and r[0] == "Adsorbate":
                    meta["adsorbate"] = r[1]
        return {
            "label": filename, "df": df, "fmt": "PSDシート", "warning": warning, "meta": meta,
            "adsorbate_guess": _guess_adsorbate(meta, filename),
        }

    # --- (b) BELMaster形式（CO2・N2共通）: シートを順に探す ---
    for sn in wb.sheetnames:
        ws = wb[sn]
        rows = _sheet_to_rows(ws)
        header_idx = _find_belmaster_header_row(rows)
        if header_idx is not None:
            df = _rows_to_df(rows, header_idx)
            for r in rows[:header_idx]:
                if r and isinstance(r[0], str) and r[0].strip().lower() in ("comment", "adsorptive", "sample mass"):
                    meta[r[0].strip()] = r[2] if len(r) > 2 else None
            return {
                "label": filename, "df": df, "fmt": "BELMaster", "warning": warning, "meta": meta,
                "adsorbate_guess": _guess_adsorbate(meta, filename),
            }

    # --- (c) フォールバック: 最初のシートで、文字列セルが多い行をヘッダーとみなす ---
    ws = wb[wb.sheetnames[0]]
    rows = _sheet_to_rows(ws)
    header_idx = None
    for i, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        non_null = [c for c in row if c is not None]
        if len(non_null) >= 2 and sum(isinstance(c, str) for c in non_null) / len(non_null) > 0.6:
            header_idx = i
            break
    if header_idx is None:
        header_idx = 0
    df = _rows_to_df(rows, header_idx)
    warning = "既知の形式(CO2 PSDシート／BELMaster)に一致しなかったため、簡易的にヘッダーを推定しました。列の意味を確認してください。"
    return {
        "label": filename, "df": df, "fmt": "フォールバック", "warning": warning, "meta": meta,
        "adsorbate_guess": "その他",
    }


def guess_column(columns, keywords):
    for kw in keywords:
        for c in columns:
            if kw in c.lower():
                return c
    return columns[0] if columns else None


# ---------------------------------------------------------------- UI
st.set_page_config(page_title="PSD グラフ表示ツール", layout="wide")
st.title("PSD グラフ表示ツール")
st.caption(
    "PSD解析出力xlsx（CO2 PSD形式／BELMaster形式）やタブ区切りテキスト（tsv/txt/csv）を"
    "アップロードすると、グラフ表示します。複数ファイルの重ね書き、吸着質ごとのグラフ分け、"
    "画像ダウンロードに対応。"
)

with st.sidebar:
    st.header("データ選択")
    uploaded = st.file_uploader(
        "ファイルをアップロード（複数選択可、xlsx/tsv/txt/csv）",
        type=["xlsx", "tsv", "txt", "csv"], accept_multiple_files=True,
    )

if not uploaded:
    st.info("左のサイドバーからファイルをアップロードしてください。")
    st.stop()

# --- 読み込み ---
datasets = {}
for uf in uploaded:
    result = load_file(uf, uf.name)
    label = uf.name
    # 同名ファイルが複数アップロードされた場合の重複回避
    suffix = 1
    base_label = label
    while label in datasets:
        suffix += 1
        label = f"{base_label} ({suffix})"
    datasets[label] = result

# --- 吸着質の選択（読み込み結果の表示も兼ねる） ---
st.subheader("吸着質の選択")
st.caption("ファイル内のメタ情報から自動判定した結果です。誤っていれば手動で修正してください。")
adsorbate_choice = {}
for label, r in datasets.items():
    if r["df"] is None:
        st.error(f"**{label}** — {r['warning']}")
        continue
    c1, c2 = st.columns([3, 1])
    with c1:
        st.write(label)
        if r["warning"]:
            st.caption(f"⚠️ {r['warning']}")
    with c2:
        guess = r["adsorbate_guess"]
        idx = ADSORBATE_OPTIONS.index(guess) if guess in ADSORBATE_OPTIONS else len(ADSORBATE_OPTIONS) - 1
        adsorbate_choice[label] = st.selectbox(
            "吸着質", ADSORBATE_OPTIONS, index=idx, key=f"ads_{label}", label_visibility="collapsed"
        )

valid_labels = [l for l, r in datasets.items() if r["df"] is not None]
if not valid_labels:
    st.stop()

# ---------------------------------------------------------------- グラフ設定（全グループ共通）
st.sidebar.markdown("---")
st.sidebar.header("グラフ設定")
mode_lines = st.sidebar.checkbox("線でつなぐ", value=True)
mode_markers = st.sidebar.checkbox("マーカーを表示", value=True)
log_x = st.sidebar.checkbox("X軸を対数表示")
log_y = st.sidebar.checkbox("Y軸を対数表示")

plot_mode = "lines+markers" if (mode_lines and mode_markers) else ("lines" if mode_lines else "markers")

# ---------------------------------------------------------------- 吸着質ごとにグループ化
groups = {}
for label in valid_labels:
    groups.setdefault(adsorbate_choice[label], []).append(label)

group_order = [g for g in ADSORBATE_OPTIONS if g in groups]

# ---------------------------------------------------------------- グラフ（吸着質ごと）
for group in group_order:
    labels_in_group = groups[group]
    st.header(f"グラフ（{group}）")

    show_flags = {}
    check_cols = st.columns(min(4, len(labels_in_group)))
    for i, label in enumerate(labels_in_group):
        with check_cols[i % len(check_cols)]:
            show_flags[label] = st.checkbox(
                Path(label).stem, value=True, key=f"show_{group}_{label}"
            )

    # このグループ内の全ファイルが持つ列の和集合（順序は初出順）
    all_columns = list(dict.fromkeys(
        c for label in labels_in_group for c in datasets[label]["df"].columns
    ))

    graph_title = st.text_input("グラフタイトル", f"PSD比較（{group}）", key=f"title_{group}")

    col_x, col_y = st.columns(2)
    with col_x:
        xlabel = st.text_input("X軸ラベル（空欄なら列名）", "", key=f"xlabel_{group}")
        x_default = guess_column(all_columns, X_HINTS)
        x_col = st.selectbox(
            "X軸に使う列", all_columns,
            index=all_columns.index(x_default) if x_default in all_columns else 0,
            key=f"x_{group}",
        )
    with col_y:
        ylabel = st.text_input("Y軸ラベル（空欄なら列名）", "", key=f"ylabel_{group}")
        y_default = guess_column(all_columns, Y_HINTS)
        y_col = st.selectbox(
            "Y軸に使う列", all_columns,
            index=all_columns.index(y_default) if y_default in all_columns else 0,
            key=f"y_{group}",
        )

    # --- 表示対象データを組み立て ---
    plot_series = {}  # label -> (x values, y values)
    skipped = []
    for label in labels_in_group:
        if not show_flags[label]:
            continue
        df = datasets[label]["df"]
        if x_col not in df.columns or y_col not in df.columns:
            skipped.append(label)
            continue
        pair = df[[x_col, y_col]].dropna()
        plot_series[label] = (pair[x_col].reset_index(drop=True), pair[y_col].reset_index(drop=True))
    if skipped:
        st.caption(f"⚠️ 選択した列が無いため除外: {', '.join(skipped)}")

    # --- 横軸の表示範囲スライダー ---
    x_range = None
    if plot_series:
        all_x = pd.concat([xy[0] for xy in plot_series.values()])
        data_min, data_max = float(all_x.min()), float(all_x.max())
        if data_min == data_max:
            data_max = data_min + 1.0
        slider_key = f"xrange_{group}_{x_col}"
        if slider_key in st.session_state:
            cur = st.session_state[slider_key]
            if cur[0] < data_min or cur[1] > data_max or cur[0] >= cur[1]:
                del st.session_state[slider_key]
        x_range = st.slider(
            "横軸の表示範囲",
            min_value=data_min, max_value=data_max, value=(data_min, data_max),
            key=slider_key,
        )

    # --- 描画 ---
    # streamlitをimportするとPlotlyの既定テンプレートが配色なしの"streamlit"に
    # 切り替わり、kaleidoでの画像書き出しがモノクロになる。各トレースに明示的な
    # 色を割り当て、テンプレートも明示指定することでこれを回避する。
    fig = go.Figure()
    for i, (label, (xs, ys)) in enumerate(plot_series.items()):
        color = TRACE_COLORS[i % len(TRACE_COLORS)]
        fig.add_trace(go.Scatter(
            x=xs, y=ys, mode=plot_mode, name=label,
            line=dict(color=color, width=2),
            marker=dict(color=color, size=5),
        ))

    xaxis_layout = dict(type="log" if log_x else "linear")
    if x_range is not None:
        lo, hi = x_range
        if log_x:
            eps = 1e-9
            xaxis_layout["range"] = [math.log10(max(lo, eps)), math.log10(max(hi, eps))]
        else:
            xaxis_layout["range"] = [lo, hi]

    fig.update_layout(
        template="plotly_white",
        title=graph_title,
        xaxis_title=xlabel or x_col,
        yaxis_title=ylabel or y_col,
        xaxis=xaxis_layout,
        yaxis=dict(type="log" if log_y else "linear"),
        hovermode="x unified",
        legend=dict(orientation="v", yanchor="top", y=1, xanchor="left", x=1.02),
        margin=dict(r=220, t=60),
        height=550,
    )

    st.plotly_chart(
        fig, width="stretch", key=f"chart_{group}",
        config={"toImageButtonOptions": {"filename": f"psd_graph_{group}"}},
    )
    st.caption("グラフ右上のカメラアイコンからもPNG画像をダウンロードできます。")

    with st.expander("画像として保存"):
        img_format = st.selectbox("形式", ["png", "svg", "pdf"], index=0, key=f"imgfmt_{group}")
        img_scale = st.slider("解像度倍率", min_value=1, max_value=4, value=2, key=f"imgscale_{group}")
        try:
            img_bytes = fig.to_image(format=img_format, scale=img_scale)
            st.download_button(
                f"グラフを{img_format.upper()}でダウンロード",
                data=img_bytes,
                file_name=f"psd_graph_{group}.{img_format}",
                mime=f"image/{img_format}" if img_format != "pdf" else "application/pdf",
                key=f"dl_{group}",
            )
        except Exception as e:
            st.info(
                "画像ダウンロードには `kaleido` パッケージが必要です（`pip install -U kaleido`）。"
                f" 現在のエラー: {e}\n"
                "インストールが難しい場合は、上のグラフ右上のカメラアイコンからPNG保存してください。"
            )

    # --- CSVダウンロード：グラフに表示中の数値（x, y1, y2, ...）のみ ---
    if plot_series:
        with st.expander("表示中データのCSVダウンロード"):
            csv_cols = {"x": list(plot_series.values())[0][0]}
            for i, (label, (xs, ys)) in enumerate(plot_series.items(), start=1):
                csv_cols[f"y{i}"] = ys
            csv_df = pd.concat(csv_cols, axis=1)
            legend_note = " / ".join(f"y{i}={label}" for i, label in enumerate(plot_series.keys(), start=1))
            st.caption(legend_note)
            csv_bytes = csv_df.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                f"{group} のグラフ数値をCSVで保存", data=csv_bytes,
                file_name=f"psd_graph_{group}.csv", key=f"csv_{group}",
            )
