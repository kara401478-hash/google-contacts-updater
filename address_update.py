"""
Google連絡先更新ツール
社内システムから取得した携帯使用者・内線・人員データを統合し、
Google連絡先インポート用CSVを自動生成する。
"""

import os
import sys
import glob
import chardet
import traceback
from datetime import datetime
from dotenv import load_dotenv

import pandas as pd

# ============================================================
# 設定読み込み
# ============================================================
load_dotenv()

BASE_PATH             = os.getenv("BASE_PATH")
INPUT_MOBILE_CSV      = os.getenv("INPUT_MOBILE_CSV",    "mobile_users.csv")
INPUT_USER_CSV        = os.getenv("INPUT_USER_CSV",       "user_list.csv")
INPUT_EXTENSION_CSV   = os.getenv("INPUT_EXTENSION_CSV",  "users_number.csv")
INPUT_FURIGANA_EXCEL  = os.getenv("INPUT_FURIGANA_EXCEL", "phone_numbers.xlsx")
OUTPUT_FILTERED_CSV   = os.getenv("OUTPUT_FILTERED_CSV",  "mobile_users_filtered.csv")
OUTPUT_USER_CSV       = os.getenv("OUTPUT_USER_CSV",      "user_address_update.csv")
EXCLUDE_KEYWORD       = os.getenv("EXCLUDE_KEYWORD",      "")
KEEP_USERS            = [u.strip() for u in os.getenv("KEEP_USERS", "").split(",") if u.strip()]
EXCLUDE_DEPT_KEYWORDS = os.getenv("EXCLUDE_DEPT_KEYWORDS", "")

# ============================================================
# ユーティリティ関数
# ============================================================

def p(base_path, filename):
    """ベースパスとファイル名を結合"""
    return os.path.join(base_path, filename)


def load_csv_with_encoding(filepath):
    """複数エンコーディングを試してCSVを読み込む"""
    for encoding in ["utf-8", "utf-8-sig", "cp932", "shift_jis"]:
        try:
            df = pd.read_csv(filepath, encoding=encoding)
            print(f"✓ {os.path.basename(filepath)} を {encoding} で読み込みました ({len(df)}件)")
            return df
        except (UnicodeDecodeError, UnicodeError):
            continue
        except Exception as e:
            print(f"エラー: {e}")
            continue
    raise ValueError(f"ファイルの読み込みに失敗しました: {filepath}")


def normalize_column_names(df):
    """日本語列名を英語キーにマッピング"""
    mapping = {
        "名前::name":       "name",
        "フリガナ::name_kana": "name_kana",
        "部門::department":  "department",
        "所属::affiliation": "affiliation",
        "退職::is_leave":    "is_leave",
        "ユーザ名":          "name",
        "内線番号":          "extension",
        "使用者":            "name",
        "番号":              "external",
    }
    mapped = [c for c in df.columns if c in mapping]
    if mapped:
        print(f"   列名マッピング: {mapped} -> {[mapping[c] for c in mapped]}")
    return df.rename(columns=mapping)


# 環境依存字の正規化マップ
VARIANT_MAP = {
    "﨑": "崎", "髙": "高", "澤": "沢", "邉": "辺", "邊": "辺",
    "德": "徳", "樂": "楽", "淸": "清", "齊": "斉", "齋": "斎",
    "龍": "竜", "廣": "広", "濵": "浜", "濱": "浜",
    "栁": "柳", "栢": "柏", "桒": "桑", "檜": "桧",
    "溫": "温", "𠮷": "吉", "𡈽": "土",
}

def normalize_variants(df):
    """環境依存字を標準字に正規化（元列は保持し _normalized 列を追加）"""
    def replace(text):
        if pd.isna(text):
            return text
        return "".join(VARIANT_MAP.get(c, c) for c in str(text))

    target_cols = ["name", "name_kana", "department", "affiliation"]
    converted = 0
    for col in df.select_dtypes(include=["object"]).columns:
        if col not in target_cols:
            continue
        new_col = f"{col}_normalized"
        df[new_col] = df[col].apply(replace)
        changed = (df[col] != df[new_col]) & df[col].notna()
        if changed.any():
            converted += changed.sum()
            print(f"   環境依存字正規化: {converted}件")
    return df


# ============================================================
# Step1: 携帯使用者CSVのフィルタリング
# ============================================================

def filter_mobile_users(base_path):
    """
    携帯使用者CSVから不要行を除外し保存する。
    - 会社名文字列を使用者列から削除
    - 保持対象ユーザー以外の080/070番号・解約・空き端末行を削除
    """
    input_file  = p(base_path, INPUT_MOBILE_CSV)
    output_file = p(base_path, OUTPUT_FILTERED_CSV)

    if not os.path.exists(input_file):
        print(f"エラー: ファイルが見つかりません: {input_file}")
        return None

    df = load_csv_with_encoding(input_file)
    original_count = len(df)

    if "使用者" not in df.columns or "番号" not in df.columns:
        print("エラー: 必要な列（使用者、番号）が見つかりません。")
        return None

    # 会社名文字列を削除
    if EXCLUDE_KEYWORD:
        df["使用者"] = df["使用者"].astype(str).str.replace(
            EXCLUDE_KEYWORD, "", regex=False
        ).str.strip()
        df["使用者"] = df["使用者"].replace("", pd.NA)
        print(f"✅ 使用者列から '{EXCLUDE_KEYWORD}' を削除しました")

    # 削除条件
    condition = (
        (~df["使用者"].isin(KEEP_USERS)) &
        (
            df["番号"].astype(str).str.match(r"^(080|070)", na=False) |
            (df["番号"].astype(str).str.strip() == "-") |
            (df["使用者"].astype(str).str.strip() == "解約")
        )
    )

    deleted = df[condition]
    df_filtered = df[~condition]

    print(f"削除行数: {len(deleted)} / 元行数: {original_count} / 残行数: {len(df_filtered)}")

    try:
        df_filtered.to_csv(output_file, index=False, encoding="utf-8-sig")
        print(f"✅ 保存完了: {output_file}")
    except Exception as e:
        df_filtered.to_csv(output_file, index=False, encoding="shift_jis")
        print(f"✅ 保存完了 (shift_jis): {output_file}")

    return df_filtered


# ============================================================
# Step2: フリガナ更新・アドレス更新用CSV生成
# ============================================================

def update_furigana(base_path):
    """
    人員CSVのフリガナをExcelの参照データで補完・上書きし保存する。
    退職者は除外。
    """
    input_path    = p(base_path, INPUT_USER_CSV)
    excel_path    = p(base_path, INPUT_FURIGANA_EXCEL)
    output_path   = p(base_path, OUTPUT_USER_CSV)

    df = load_csv_with_encoding(input_path)

    required_cols = ["名前::name", "フリガナ::name_kana", "部門::department",
                     "所属::affiliation", "退職::is_leave"]
    df_filtered = df[[c for c in required_cols if c in df.columns]].copy()

    # 退職者除外
    if "退職::is_leave" in df_filtered.columns:
        df_filtered = df_filtered[df_filtered["退職::is_leave"] != True]

    # フリガナ補完
    furigana_df = pd.read_excel(excel_path, sheet_name=0)
    furigana_dict = dict(zip(furigana_df.iloc[:, 0], furigana_df.iloc[:, 1]))

    def _update(row):
        name = row["名前::name"]
        if name in furigana_dict and pd.notna(furigana_dict[name]):
            return furigana_dict[name]
        return row.get("フリガナ::name_kana", "")

    df_filtered["フリガナ::name_kana"] = df_filtered.apply(_update, axis=1)

    if "退職::is_leave" in df_filtered.columns:
        df_filtered = df_filtered.drop(columns=["退職::is_leave"])

    df_filtered.to_csv(output_path, index=False, encoding="cp932")
    updated = len([n for n in df_filtered["名前::name"] if n in furigana_dict])
    print(f"✅ フリガナ更新完了: {updated}件 -> {output_path}")
    return df_filtered


# ============================================================
# Step3: Google連絡先CSV生成
# ============================================================

def build_google_contacts(base_path):
    """
    人員・内線・外線データを統合し、Google連絡先用CSVを生成する。
    """
    main_file      = p(base_path, OUTPUT_USER_CSV)
    extension_file = p(base_path, INPUT_EXTENSION_CSV)
    external_file  = p(base_path, OUTPUT_FILTERED_CSV)

    print("\n1. メインデータの読み込み...")
    main_df = load_csv_with_encoding(main_file)
    main_df = normalize_column_names(main_df)
    main_df = normalize_variants(main_df)

    print("\n2. 退職者の除外...")
    if "is_leave" in main_df.columns:
        main_df = main_df[~main_df["is_leave"].isin([True, "TRUE", "True", 1, "1"])]

    print("\n3. 無効データの除外...")
    if EXCLUDE_DEPT_KEYWORDS:
        for col in ["department", "affiliation"]:
            if col in main_df.columns:
                before = len(main_df)
                main_df = main_df[
                    ~main_df[col].astype(str).str.contains(
                        EXCLUDE_DEPT_KEYWORDS, case=False, na=False
                    )
                ]
                print(f"   {col} 除外: {before - len(main_df)}件")

    print("\n4. 内線・外線データの処理...")
    ext_df = None
    mob_df = None

    if os.path.exists(extension_file):
        ext_df = load_csv_with_encoding(extension_file)
        ext_df = normalize_column_names(ext_df)
        ext_df = normalize_variants(ext_df)

    if os.path.exists(external_file):
        mob_df = load_csv_with_encoding(external_file)
        mob_df = normalize_column_names(mob_df)
        mob_df = normalize_variants(mob_df)

    print("\n5. データマッチング...")
    main_df["extension"] = ""
    main_df["external"]  = ""
    name_col = "name_normalized" if "name_normalized" in main_df.columns else "name"

    for src_df, target_col in [(ext_df, "extension"), (mob_df, "external")]:
        if src_df is None:
            continue
        src_name = "name_normalized" if "name_normalized" in src_df.columns else "name"
        matched = 0
        for idx, row in main_df.iterrows():
            hit = src_df[src_df[src_name] == row[name_col]]
            if not hit.empty:
                main_df.at[idx, target_col] = hit.iloc[0].get(target_col, "")
                matched += 1
        print(f"   {target_col} マッチング: {matched}/{len(main_df)}件")

    print("\n6. 出力フォーマット作成...")
    result_df = main_df[["name", "name_kana", "department", "affiliation",
                          "extension", "external"]].copy()
    result_df = result_df.fillna("")
    result_df = result_df.rename(columns={
        "name":        "Name",
        "name_kana":   "Given Name Yomi",
        "department":  "Organization 1 - Name",
        "affiliation": "Organization 1 - Yomi Name",
        "extension":   "Phone 1 - Value",
        "external":    "Phone 2 - Value",
    })

    print("\n7. 内線・外線なしデータの除外...")
    before = len(result_df)
    result_df = result_df[
        (result_df["Phone 1 - Value"].astype(str).str.strip() != "") |
        (result_df["Phone 2 - Value"].astype(str).str.strip() != "")
    ]
    print(f"   除外: {before - len(result_df)}件 / 残: {len(result_df)}件")

    print("\n8. 結果の保存...")
    timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = p(base_path, f"google_contacts_{timestamp}.csv")
    result_df.to_csv(output_file, index=False, encoding="utf-8-sig")
    print(f"✅ 保存完了: {output_file} ({len(result_df)}件)")

    return result_df, output_file


# ============================================================
# Step4: 電話番号列の文字列変換 & 組織名結合
# ============================================================

def detect_encoding(file_path):
    """chardetでエンコードを自動検出"""
    with open(file_path, "rb") as f:
        result = chardet.detect(f.read(10000))
    return result.get("encoding")


def postprocess_google_contacts(base_path):
    """
    生成済みのGoogle連絡先CSVに対して後処理を行う。
    - Phone 1 - Value を文字列型に変換
    - Organization Name と Yomi Name を結合
    """
    pattern = p(base_path, "google_contacts_*.csv")
    files   = glob.glob(pattern)

    if not files:
        print("Google連絡先ファイルが見つかりません。")
        return

    print(f"対象ファイル: {len(files)}個")

    for file_path in files:
        print(f"\n処理中: {os.path.basename(file_path)}")
        detected = detect_encoding(file_path)
        df = None

        for enc in [detected, "utf-8-sig", "cp932", "shift_jis", "utf-8"]:
            if enc is None:
                continue
            try:
                df = pd.read_csv(file_path, dtype=object, encoding=enc)
                used_enc = enc
                break
            except Exception:
                continue

        if df is None:
            print("読み込み失敗")
            continue

        # Phone 1 - Value を文字列変換
        phone_cols = [c for c in df.columns if "phone" in c.lower() and "value" in c.lower()]
        if phone_cols:
            col = phone_cols[0]
            def _clean(v):
                if pd.isna(v) or str(v).strip() == "":
                    return ""
                s = str(v).strip()
                return s[:-2] if s.endswith(".0") else s
            df[col] = df[col].apply(_clean).astype(str)
            print(f"✅ {col} を文字列変換しました")

        # Organization Name + Yomi Name を結合
        org_name = next((c for c in df.columns if "organization" in c.lower()
                         and "name" in c.lower() and "yomi" not in c.lower()), None)
        org_yomi = next((c for c in df.columns if "organization" in c.lower()
                         and "yomi" in c.lower()), None)

        if org_name and org_yomi:
            def _combine(row):
                n = str(row[org_name]).strip() if pd.notna(row[org_name]) else ""
                y = str(row[org_yomi]).strip() if pd.notna(row[org_yomi]) else ""
                n = "" if n == "nan" else n
                y = "" if y == "nan" else y
                if not n and not y:
                    return ""
                if not n:
                    return y
                if not y or n == y:
                    return n
                return f"{n}\u3000{y}"
            df[org_name] = df.apply(_combine, axis=1)
            print(f"✅ {org_name} に読み方を結合しました")

        # 保存
        save_enc = "utf-8-sig" if used_enc in ["utf-8", "utf-8-sig"] else used_enc
        df.to_csv(file_path, index=False, encoding=save_enc)
        print(f"✅ 上書き保存: {os.path.basename(file_path)} ({save_enc})")


# ============================================================
# メイン処理
# ============================================================

def main():
    print("=" * 60)
    print("Google連絡先更新ツール")
    print("=" * 60)

    if not BASE_PATH:
        print("エラー: .env の BASE_PATH が設定されていません。")
        sys.exit(1)

    # Step1: 携帯使用者フィルタリング
    print("\n[Step1] 携帯使用者データのフィルタリング")
    filter_mobile_users(BASE_PATH)

    # Step2: フリガナ更新
    print("\n[Step2] フリガナ更新・アドレス更新用CSV生成")
    update_furigana(BASE_PATH)

    # Step3: Google連絡先CSV生成
    print("\n[Step3] Google連絡先CSV生成")
    build_google_contacts(BASE_PATH)

    # Step4: 後処理（電話番号変換・組織名結合）
    print("\n[Step4] 後処理（電話番号変換・組織名結合）")
    postprocess_google_contacts(BASE_PATH)

    print("\n" + "=" * 60)
    print("処理完了!")
    print("=" * 60)


if __name__ == "__main__":
    main()
