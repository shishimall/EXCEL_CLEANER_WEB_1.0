# excel_cleaner_web_0.8.2.py

import streamlit as st
import pandas as pd
from sklearn.preprocessing import LabelEncoder
from io import BytesIO

st.set_page_config(page_title="Excel Cleaner Web", layout="wide")

st.title("🧹 Excel Cleaner Web")
st.caption("欠損補完とエンコードだけを行い、全行を出力する列操作専用アプリ（v0.8.2）")

# ---------- Session keys ----------
if "processed_df" not in st.session_state:
    st.session_state.processed_df = None
if "output_filename" not in st.session_state:
    st.session_state.output_filename = None
if "output_bytes" not in st.session_state:
    st.session_state.output_bytes = None

uploaded_file = st.file_uploader("Excelファイルをドラッグ＆ドロップまたは選択してください", type=["xlsx", "xls"])

if uploaded_file:
    # Excel 読み込みとシート選択
    excel = pd.ExcelFile(uploaded_file)
    sheet = st.selectbox("読み込むシートを選択", excel.sheet_names)

    if sheet:
        # ✅ 全データの原本を保持
        original_df = excel.parse(sheet)
        original_df.reset_index(drop=True, inplace=True)

        st.subheader("🔘 出力対象のカラム選別（デフォルト：全カラムON）")

        cols = original_df.columns.tolist()

        # === 追加: 一括操作ボタン ===
        b1, b2 = st.columns([1, 1])
        with b1:
            if st.button("全解除（チェック全OFF）", use_container_width=True):
                for i in range(len(cols)):
                    st.session_state[f"col_{i}"] = False
        with b2:
            if st.button("全選択（チェック全ON）", use_container_width=True):
                for i in range(len(cols)):
                    st.session_state[f"col_{i}"] = True

        # 2列グリッドでチェックボックス（値は session_state から読む）
        selected = []
        left, right = st.columns(2)
        for i, col in enumerate(cols):
            default = st.session_state.get(f"col_{i}", True)  # 既定は全ON
            target = left if i % 2 == 0 else right
            if target.checkbox(col, value=default, key=f"col_{i}"):
                selected.append(col)

        if not selected:
            st.warning("少なくとも1つ以上のカラムを選択してください。")
        else:
            # プレビュー（先頭5行のみ表示）
            st.subheader("🔍 プレビュー（出力対象列のみ・先頭5行）")
            st.dataframe(original_df[selected].head(), use_container_width=True)

            st.markdown("---")
            st.subheader("🛠️ 各カラムごとの処理方法を選択")

            # 各列の処理オプションを UI で指定
            options = {}
            for col in selected:
                c1, c2, c3, c4, c5 = st.columns([2, 1.5, 1.2, 1.7, 2])
                with c1:
                    st.markdown(f"**{col}**")
                with c2:
                    st.write(str(original_df[col].dtype))
                with c3:
                    st.write(f"欠損: {int(original_df[col].isna().sum())}")
                with c4:
                    fill_opt = st.selectbox("補完", ["（なし）", "平均", "最頻値", "0", "空文字"], key=f"fill_{col}")
                with c5:
                    enc_opt = st.selectbox("エンコード", ["（なし）", "ラベルエンコード"], key=f"enc_{col}")
                options[col] = {"fill": fill_opt, "encode": enc_opt}

            # 実行ボタン
            if st.button("✅ 補完とエンコードを適用", type="primary"):
                processed_df = original_df[selected].copy()
                processed_df.reset_index(drop=True, inplace=True)

                for col, opt in options.items():
                    fill = opt["fill"]
                    encode = opt["encode"]

                    # 欠損補完
                    if fill == "平均" and pd.api.types.is_numeric_dtype(processed_df[col]):
                        processed_df[col] = processed_df[col].fillna(processed_df[col].mean())
                    elif fill == "最頻値":
                        mode_val = processed_df[col].mode().iloc[0] if not processed_df[col].mode().empty else None
                        if mode_val is not None:
                            processed_df[col] = processed_df[col].fillna(mode_val)
                    elif fill == "0":
                        processed_df[col] = processed_df[col].fillna(0)
                    elif fill == "空文字":
                        processed_df[col] = processed_df[col].fillna("")

                    # エンコード
                    if encode == "ラベルエンコード":
                        series = processed_df[col].astype(str).fillna("")
                        le = LabelEncoder()
                        processed_df[col] = le.fit_transform(series)

                # 結果をセッションに保存
                st.session_state.processed_df = processed_df

                # --- Excel 書き出し（BytesIO） + 見栄え調整 ---
                base = uploaded_file.name.rsplit(".", 1)[0]
                output_filename = f"{base}_cleaned.xlsx"
                buffer = BytesIO()

                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    processed_df.to_excel(writer, index=False, sheet_name="cleaned")
                    ws = writer.book["cleaned"]

                    # ヘッダー固定
                    ws.freeze_panes = "A2"

                    # フィルター
                    from openpyxl.utils import get_column_letter
                    last_col = get_column_letter(ws.max_column)
                    ws.auto_filter.ref = f"A1:{last_col}{ws.max_row}"

                    # 列幅オート（上限60）
                    for col_idx in range(1, ws.max_column + 1):
                        letter = get_column_letter(col_idx)
                        max_len = 0
                        for cell in ws[letter]:
                            try:
                                v = cell.value
                                if v is None:
                                    continue
                                v = str(v)
                                if len(v) > max_len:
                                    max_len = len(v)
                            except Exception:
                                pass
                        ws.column_dimensions[letter].width = min(max_len + 2, 60)

                st.session_state.output_bytes = buffer.getvalue()
                st.session_state.output_filename = output_filename

                st.success("処理が完了しました！下部のダウンロードから保存できます。")

# ---- ページ最下部の固定コンテナ（常時表示） ----
st.markdown("---")
bottom = st.container()

with bottom:
    st.subheader("📥 ダウンロード")
    if st.session_state.processed_df is None:
        st.caption("まだ加工が実行されていません。ボタンは無効化表示です。")
        st.button("📥 加工済みExcelをダウンロード（全行出力・ヘッダ固定/幅自動/フィルタ付き）", disabled=True, use_container_width=True)
    else:
        st.caption("加工後プレビュー（先頭5行）")
        st.dataframe(st.session_state.processed_df.head(), use_container_width=True)

        st.download_button(
            label="📥 加工済みExcelをダウンロード（全行出力・ヘッダ固定/幅自動/フィルタ付き）",
            data=st.session_state.output_bytes,
            file_name=st.session_state.output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )
