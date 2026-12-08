import streamlit as st
import pandas as pd
from datetime import datetime
import io

# ページ全体のレイアウト設定（ワイド表示）
st.set_page_config(layout="wide", page_title="銀行・CNSデータ 統合管理ツール", page_icon="🏦")
st.title("🏦 銀行・CNSデータ 統合管理ツール")

# タブ構成（全4タブ）
tab1, tab2, tab3, tab4 = st.tabs([
    "引き落としデータ作成（書き出し）",                                       # タブ1
    "入金データ変換（読み込み）",                                             # タブ2
    "CNSコンビニ収納データ作成（17列CSV）",      # タブ3
    "CNSコンビニ収納データ取込（入金データ＋入金マスタ）"          # タブ4
])


# =====================================================================
# 🛠️ 共通ヘルパー関数（Shift-JIS/CP932のバイト数基準で正確にパディング/カットする）
# =====================================================================
def sjis_ljust(string, length):
    string = str(string).strip() if pd.notnull(string) and str(string).lower() != 'nan' else ""
    encoded = string.encode('cp932', errors='ignore')
    if len(encoded) >= length:
        cut_str = encoded[:length].decode('cp932', errors='ignore')
        cut_encoded = cut_str.encode('cp932', errors='ignore')
        return cut_str + (' ' * (length - len(cut_encoded)))
    return string + (' ' * (length - len(encoded)))

def sjis_zfill(string, length):
    string = str(string).strip() if pd.notnull(string) and str(string).lower() != 'nan' else ""
    encoded = string.encode('cp932', errors='ignore')
    if len(encoded) >= length:
        cut_str = encoded[:length].decode('cp932', errors='ignore')
        cut_encoded = cut_str.encode('cp932', errors='ignore')
        return ('0' * (length - len(cut_encoded))) + cut_str
    return ('0' * (length - len(encoded))) + string

def sjis_zfill_ljust(string, length):
    string = str(string).strip() if pd.notnull(string) and str(string).lower() != 'nan' else ""
    encoded = string.encode('cp932', errors='ignore')
    if len(encoded) >= length:
        cut_str = encoded[:length].decode('cp932', errors='ignore')
        cut_encoded = cut_str.encode('cp932', errors='ignore')
        return cut_str + ('0' * (length - len(cut_encoded)))
    return string + ('0' * (length - len(encoded)))

def fix_120_bytes(text_or_bytes):
    if isinstance(text_or_bytes, bytes):
        b = text_or_bytes[:120].ljust(120, b" ")
    else:
        b = str(text_or_bytes).encode("cp932", errors="replace")[:120].ljust(120, b" ")
    return b.decode("cp932", errors="replace")


# =====================================================================
# 📤 タブ1：引き落としデータ作成（書き出し）【千葉銀行ヘッダー整形・フッター120文字確定版】
# =====================================================================
with tab1:
    st.subheader("📤 引き落とし用ファイル（全銀協形式）作成")
    st.markdown("依頼エクセルから全銀協規格フォーマットの引き落としデータを生成します。")
    target_bank = st.radio("提出先", ["千葉銀行", "京葉銀行"], key="tab1_bank_radio")
    target_date = st.date_input("振込指定日", key="tab1_target_date")
    month_day = target_date.strftime("%m%d")
    uploaded_excel = st.file_uploader("依頼エクセルをアップロードしてください（.xlsx）", type=["xlsx"], key="tab1_uploader")
    
    if uploaded_excel:
        df = pd.read_excel(uploaded_excel)
        
        required_cols = ['銀行ID', '支店ID', '普/当', '口座番号', 'ｺｳｻﾞﾒｲ', '請求額（前期未収含む）', '整理番号']
        if not all(col in df.columns for col in required_cols):
            st.error(f"❌ エラー：必須列が不足しています。必要列: {required_cols}")
        elif df['請求額（前期未収含む）'].isnull().any():
            st.warning("⚠️ 警告：金額が空欄の行があります。")
        else:
            if st.button("提出用ファイルを作成", key="tab1_exec_btn"):
                data_lines = []
                total_amount = 0
                record_count = 0
                
                for _, row in df.iterrows():
                    amt = int(row['請求額（前期未収含む）'])
                    total_amount += amt
                    record_count += 1
                    
                    bank_id_4桁 = str(row['銀行ID']).strip().zfill(4)
                    p_bank_id = "2" + bank_id_4桁
                    
                    if target_bank == "京葉銀行":
                        p_space1 = " " * 15
                        p_branch_id = sjis_zfill(str(row['支店ID']).strip(), 3)
                        p_space2 = " " * 19
                        p_acc_type = sjis_zfill(str(row['普/当']).strip(), 1)
                        p_acc_num = sjis_zfill(str(row['口座番号']).strip(), 7)
                        p_name = sjis_ljust(row['ｺｳｻﾞﾒｲ'], 30)
                        p_amt = sjis_zfill(str(amt), 10)
                        p_kbn = sjis_zfill("0", 1)
                        
                        nyukin_val = str(row.get('入金番号', '')).strip().replace("-", "")
                        if not nyukin_val or nyukin_val.lower() == 'nan': 
                            nyukin_val = "0"
                        p_nyukin = sjis_zfill(nyukin_val, 13)
                        
                        seiri_val = str(row['整理番号']).strip()
                        p_seiri = sjis_zfill(seiri_val, 7)
                        p_unused = sjis_zfill("0", 1)
                        
                        line_str = (
                            p_bank_id + p_space1 + p_branch_id + p_space2 +
                            p_acc_type + p_acc_num + p_name + p_amt +
                            p_kbn + p_nyukin + p_seiri + p_unused
                        )
                    else:
                        p_branch_id = sjis_zfill(str(row['支店ID']).strip(), 3)
                        p_acc_type = sjis_zfill(str(row['普/当']).strip(), 1)
                        p_acc_num = sjis_zfill(str(row['口座番号']).strip(), 7)
                        p_name = sjis_ljust(row['ｺｳｻﾞﾒｲ'], 30)
                        p_amt = sjis_zfill(str(amt), 10)
                        
                        kotei_val = str(row.get('固定値', '0')).strip()
                        if not kotei_val or kotei_val.lower() == 'nan': 
                            kotei_val = "0"
                        p_kbn = sjis_zfill(kotei_val, 2)
                        
                        p_bank_code_2134 = "2134"
                        
                        seiri_val = str(row['整理番号']).strip()
                        p_seiri = sjis_zfill_ljust(seiri_val, 6)
                        
                        nyukin_val = str(row.get('入金番号', '')).strip().replace("-", "")
                        if not nyukin_val or nyukin_val.lower() == 'nan': 
                            nyukin_val = "0"
                        p_nyukin = sjis_zfill_ljust(nyukin_val, 8)
                        
                        branch_code_str = sjis_zfill(str(row['支店ID']).strip(), 3)
                        
                        line_str = (
                            p_bank_id +             
                            " " * 9 +               
                            branch_code_str +       
                            sjis_ljust("ﾏｸﾊﾘ", 10) +    
                            " " * 3 +               
                            p_acc_type +            
                            p_acc_num +             
                            p_name +                
                            p_amt +                 
                            p_kbn +                 
                            p_bank_code_2134 +      
                            p_seiri +               
                            p_nyukin +              
                            " " * 4                 
                        )
                    
                    data_lines.append(fix_120_bytes(line_str))
                
                # 1行目（ヘッダーレコード）：京葉銀行と同じ項目分割形式で組み立て
                if target_bank == "京葉銀行":
                    h_code = "1"
                    h_data_type = "911"
                    h_client_code = sjis_zfill("0000935493", 10)
                    h_client_name = sjis_ljust("ｼﾔ)ﾁﾊﾞﾆｼﾎｳｼﾞﾝｶｲ", 30)
                    h_space1 = " " * 10
                    h_date = sjis_zfill(month_day, 4)
                    h_bank_code = sjis_zfill("0522", 4)
                    h_bank_name = sjis_ljust("ｹｲﾖｳｷﾞﾝｺｳ", 10)
                    h_space_mid = " " * 1
                    h_branch_code = sjis_zfill("447", 3)
                    h_branch_name = sjis_ljust("ﾏｸﾊﾘｼﾃﾝ", 10)
                    h_space_mid2 = " " * 3
                    h_account_type = sjis_zfill("1", 1)
                    h_account_num = sjis_zfill("1273441", 7)
                    h_space2 = " " * 18
                    
                    header_str = (
                        h_code + h_data_type + h_client_code + h_client_name +
                        h_space1 + h_date + h_bank_code + h_bank_name +
                        h_space_mid + h_branch_code + h_branch_name +
                        h_space_mid2 + h_account_type + h_account_num + h_space2
                    )
                else:
                    h_code = "1"
                    h_data_type = "91"
                    h_client_code = sjis_zfill("0000060922", 10)
                    h_client_name = sjis_ljust("ｼﾔ)ﾁﾊﾞﾆｼﾎｳｼﾞﾝｶｲ", 30)
                    h_space1 = " " * 19
                    h_date = sjis_zfill(month_day, 4)
                    h_bank_code = sjis_zfill("0134", 4)
                    h_bank_name = sjis_ljust("ﾁﾊﾞ", 10)
                    h_space_mid = " " * 12
                    h_branch_code = sjis_zfill("002", 3)
                    h_branch_name = sjis_ljust("ﾏｸﾊﾘ", 10)
                    h_space_mid2 = " " * 12
                    h_account_type = sjis_zfill("1", 1)
                    h_account_num = sjis_zfill("1122028", 7)
                    h_space2 = " " * 17
                    
                    header_str = (
                        h_code + h_data_type + h_client_code + h_client_name +
                        h_space1 + h_date + h_bank_code + h_bank_name +
                        h_space_mid + h_branch_code + h_branch_name +
                        h_space_mid2 + h_account_type + h_account_num + h_space2
                    )

                header = fix_120_bytes(header_str)

                # トレーラレコード（先頭 '8'）：120バイト・120文字に確定パディング
                footer_raw = (
                    f"8"
                    f"{str(record_count).zfill(5)}"
                    f"{str(total_amount).zfill(12)}"
                    f"{str(total_amount).zfill(12)}"
                    f"{'0' * 21}"
                    f"{str(record_count).zfill(5)}"
                    f"{str(total_amount).zfill(12)}"
                    f"{'0' * 6}"
                )
                footer = fix_120_bytes(footer_raw)
                
                # エンドレコード（先頭 '9'）：120バイト・120文字に確定パディング
                end_line = fix_120_bytes("9")
                
                final_output = [header] + data_lines + [footer] + [end_line]
                output_text = "\r\n".join(final_output)
                
                st.download_button(
                    label=f"💾 {target_bank}用データを作成", 
                    data=output_text.encode('cp932', errors='replace'), 
                    file_name="KOZKT.dat" if target_bank == "京葉銀行" else f"demand_{target_bank}_{datetime.now().strftime('%Y%m%d_%H%M')}.dat",
                    key="tab1_dl"
                )


# =====================================================================
# 📥 タブ2：入金データ変換（読み込み）
# =====================================================================
with tab2:
    st.subheader("📥 入金データ読み込み・変換")
    st.markdown("入金データを読み込み、結果区分や入金額を追加して変換します。")
    
    col1, col2 = st.columns(2)
    with col1:
        bank = st.selectbox("読み込む銀行", ["千葉銀行", "京葉銀行"], key="tab2_bank")
    with col2:
        processing_date = st.date_input("処理日（入金日）を入力", value=datetime.now(), key="tab2_date")
        proc_date_str = processing_date.strftime("%Y/%m/%d")

    uploaded_file = st.file_uploader("入金データファイルをアップロードしてください（千葉銀行: .csv / 京葉銀行: .dat, .txt）", type=["csv", "txt", "dat"], key="tab2_uploader")
    
    keiyo_result_mapping = {
        "0": "入金",
        "1": "資金不足",
        "2": "預金取引無",
        "3": "預金者都合",
        "4": "振替依頼書なし",
        "8": "委託者都合",
        "9": "その他"
    }

    chiba_result_mapping = {
        "0": "入金", "1": "残保無", "2": "口座無", "3": "預金者都合",
        "4": "振替依頼書無", "8": "委託者都合", "9": "その他"
    }

    if uploaded_file:
        try:
            raw_bytes = uploaded_file.read()
            try:
                raw = raw_bytes.decode("cp932", errors="ignore")
            except Exception:
                raw = raw_bytes.decode("utf-8", errors="ignore")
                
            lines = raw.splitlines()
            parsed = []
            today_str = datetime.now().strftime("%Y/%m/%d")
            
            for line in lines:
                if not line.strip().startswith("2"):  
                    continue
                
                if bank == "京葉銀行":
                    b_line = line.encode("cp932", errors="ignore")
                    if len(b_line) < 120:  
                        continue
                    try:
                        seikyu_amt = int(b_line[80:90].decode("cp932", errors="ignore").strip())
                        last_digit = b_line[111:112].decode("cp932", errors="ignore").strip()
                        result_text = keiyo_result_mapping.get(last_digit, "その他")
                        nyukin_amt = seikyu_amt if last_digit == "0" else 0
                        raw_nyukin_part = b_line[94:104].decode("cp932", errors="ignore").strip()
                        nyukin_val = int(pd.to_numeric(pd.Series([raw_nyukin_part]), errors='coerce').fillna(0).iloc[0])
                        seiri_num = str(nyukin_val)
                        
                        row = {
                            "銀行ID": b_line[1:5].decode("cp932", errors="ignore").strip(), 
                            "支店ID": b_line[20:23].decode("cp932", errors="ignore").strip(),
                            "普/当": b_line[42:43].decode("cp932", errors="ignore").strip(), 
                            "口座番号": b_line[43:50].decode("cp932", errors="ignore").strip(),
                            "ｺｳｻﾞﾒｲ": b_line[50:80].decode("cp932", errors="ignore").strip(), 
                            "請求額": seikyu_amt, 
                            "入金額": nyukin_amt, 
                            "結果区分": result_text,
                            "整理番号": seiri_num, 
                            "入金番号": nyukin_val,
                            "処理日時": proc_date_str,
                            "入力日": today_str        
                        }
                        parsed.append(row)
                    except Exception:
                        continue
                else:
                    cols = [c.strip() for c in line.split(",")]
                    if len(cols) < 12:
                        continue
                    try:
                        bank_id = cols[1]
                        branch_id = cols[2]
                        acc_type = cols[3]
                        acc_num = cols[4]
                        koza_mei = cols[7]
                        seikyu_amt = int(cols[8])
                        last_digit = cols[11]
                        
                        result_text = chiba_result_mapping.get(last_digit, "その他")
                        nyukin_amt = seikyu_amt if last_digit == "0" else 0
                        
                        raw_col1