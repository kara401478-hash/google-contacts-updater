# google-contacts-updater

社内システムから取得した携帯使用者・内線・人員データを統合し、
Google連絡先インポート用CSVを自動生成するツールです。

## 機能

- 携帯使用者CSVから不要行（解約・空き端末など）を自動除外
- 人員CSVのフリガナをExcel参照データで自動補完
- 退職者の自動除外
- 環境依存字（髙・﨑・邊など）の正規化（マッチング精度向上）
- 内線・外線データを名前でマッチングして統合
- Google連絡先インポート用フォーマットに変換・保存
- 電話番号列の文字列型変換・組織名の読み方結合

## 必要環境

- Python 3.x
- 以下のパッケージ

```
pip install pandas openpyxl chardet python-dotenv
```

## セットアップ

1. `.env.example` をコピーして `.env` を作成
2. `.env` に各種設定を入力

```
BASE_PATH=\\your_server\path\to\folder
INPUT_MOBILE_CSV=mobile_users.csv
INPUT_USER_CSV=user_list.csv
INPUT_EXTENSION_CSV=users_number.csv
INPUT_FURIGANA_EXCEL=phone_numbers.xlsx
OUTPUT_FILTERED_CSV=mobile_users_filtered.csv
OUTPUT_USER_CSV=user_address_update.csv
EXCLUDE_KEYWORD=your_company_name
KEEP_USERS=User A,User B
EXCLUDE_DEPT_KEYWORDS=INVALID_DEPT|OTHER_INVALID
```

3. スクリプトを実行

```
python address_update.py
```

## 処理フロー

1. 携帯使用者CSVのフィルタリング（解約・不要行の除外）
2. フリガナ更新・アドレス更新用CSV生成
3. 内線・外線データとのマッチングによるGoogle連絡先CSV生成
4. 後処理（電話番号変換・組織名結合）
