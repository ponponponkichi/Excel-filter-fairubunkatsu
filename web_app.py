import streamlit as st
import pandas as pd
import openpyxl
import datetime
import io
import zipfile
import re

# --------------------------------------------------------------------
# ■ ページ基本設定
# --------------------------------------------------------------------
st.set_page_config(
    page_title="Excel_指定列でフィルタしてファイル分割",
    layout="centered"
)

# 大タイトル（上下の余白を極限までカット）
st.markdown("""
    <div style="margin-top: 5px; margin-bottom: 0px;">
        <h1 style="font-size: 2.0rem; color: var(--text-color); font-weight: 700; border: none; padding: 0; margin: 0;">
            Excel_指定列でフィルタしてファイル分割
        </h1>
    </div>
""", unsafe_allow_html=True)
st.caption("指定したExcelファイルを、特定の列の値に基づいて複数のファイルに分割し、ZIPでまとめてダウンロードします。")

# --------------------------------------------------------------------
# ■ 1. ファイル選択セクション
# --------------------------------------------------------------------
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 25px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            1. 分割したいExcelファイルのアップロード
        </h2>
    </div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "分割したいExcelファイル（.xlsx, .xls）を1つ選択、またはドロップしてください",
    type=["xlsx", "xls"],
    accept_multiple_files=False
)

# --------------------------------------------------------------------
# ■ 2. 基準列の指定セクション
# --------------------------------------------------------------------
st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            2. 分割の基準となる【列】を指定
        </h2>
    </div>
""", unsafe_allow_html=True)

column_letter = st.text_input("アルファベットで列を指定してください (例: A, B, AA など)", value="A")

# --------------------------------------------------------------------
# ■ 3. オプション指定セクション
# --------------------------------------------------------------------
st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            3. ファイル名オプション
        </h2>
    </div>
""", unsafe_allow_html=True)

add_date = st.checkbox("分割後のファイル名に処理日付を追加する (例: ..._20260705.xlsx)")

# --------------------------------------------------------------------
# ■ 4. 処理実行 & ダウンロード
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

if st.button("処理を実行する", type="primary", use_container_width=True):
    if not uploaded_file:
        st.warning("ファイルがアップロードされていません。")
    elif not column_letter or not re.match(r'^[A-Z]+$', column_letter.strip().upper()):
        st.warning("列の指定は半角アルファベットで行ってください。(例: A, C, AA)")
    else:
        try:
            with st.spinner("処理を実行中..."):
                column_letter_upper = column_letter.strip().upper()
                
                # Excelファイルを読み込む
                df = pd.read_excel(uploaded_file, sheet_name=0)
                
                # 列インデックスの取得
                try:
                    col_index = openpyxl.utils.column_index_from_string(column_letter_upper) - 1
                    if col_index < 0 or col_index >= len(df.columns):
                        raise ValueError
                    target_column_name = df.columns[col_index]
                except (ValueError, IndexError):
                    raise ValueError(f"指定された列 '{column_letter_upper}' は無効か、データ範囲外です。")

                # ユニーク値の取得
                unique_values = df[target_column_name].dropna().unique()
                
                if len(unique_values) == 0:
                    raise ValueError(f"指定列 '{target_column_name}' に分割できるデータが見つかりませんでした。")

                # 元のファイル名を取得（拡張子除く）
                base_name = uploaded_file.name.rsplit('.', 1)[0]
                
                # ZIPファイル作成の準備
                zip_buffer = io.BytesIO()
                created_files_count = 0
                
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                    for value in unique_values:
                        filtered_df = df[df[target_column_name] == value]
                        
                        # ファイル名に使えない文字をアンダースコアに置換
                        safe_value = re.sub(r'[\\/*?:"<>|]', '_', str(value))
                        
                        # 出力ファイル名を生成
                        output_filename = f"{base_name}_{safe_value}"
                        if add_date:
                            timestamp = datetime.datetime.now().strftime("%Y%m%d")
                            output_filename += f"_{timestamp}"
                        output_filename += ".xlsx"
                        
                        # メモリ上でExcelファイルを書き出し
                        excel_buffer = io.BytesIO()
                        with pd.ExcelWriter(excel_buffer, engine='xlsxwriter') as writer:
                            filtered_df.to_excel(writer, index=False)
                        
                        # ZIPに書き込み
                        zip_file.writestr(output_filename, excel_buffer.getvalue())
                        created_files_count += 1

                st.success(f"処理完了！ {created_files_count} 個のファイルに分割しました。下のボタンからZIPファイルをダウンロードしてください。")
                
                # ダウンロードボタンの表示
                zip_filename = f"{base_name}_分割結果.zip"
                if add_date:
                    zip_filename = f"{base_name}_分割結果_{datetime.datetime.now().strftime('%Y%m%d')}.zip"
                    
                st.download_button(
                    label="分割されたファイル(ZIP)をダウンロードする",
                    data=zip_buffer.getvalue(),
                    file_name=zip_filename,
                    mime="application/zip",
                    use_container_width=True
                )

        except Exception as e:
            st.error(f"処理中にエラーが発生しました:\n{e}")

# --------------------------------------------------------------------
# ■ 説明インフォメーション
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
with st.expander("詳細な仕様・前提条件を確認する"):
    st.markdown("""
    **【機能概要】**
    * アップロードしたExcelファイルを、指定列のデータ種類別に分割します。
    * 例えば、A列に「総務部」「財務部」が混在している場合、「総務部」だけのファイル、「財務部」だけのファイルに分割します。
    * ウェブアプリの仕様上、分割後のファイルは1つのZIPファイルにまとめられてダウンロードされます。

    **【前提条件】**
    * 見出しは1行目にあることを前提としています。
    * 指定した列にデータが存在しない場合や、アルファベットの指定がデータ範囲を超えている場合はエラーになります。
    """)