resume_auto_project/                ← リポジトリ / VSCode プロジェクトのルート

│
├─ input/                     ← 読み取り用（①）
│   ├─ resume_template.xlsx         ← ベース履歴書( 厚生省推奨版)
│   └─ sample.txt                   ← 志望動機・希望職種など
│
├─ output/                    ← 作成後の履歴書（②）
│   └─ (自動生成される履歴書をここに保存)
│
├─ temp_extracted/                  ← ZIP展開用（③）
│   └─ (Pythonで履歴書展開・画像読み込み用の一時フォルダ)→なし
│
├─ auto_resume.py                   ← Pythonコード本体
├─ requirements.txt                 ← 使用ライブラリ（openpyxlなど）
└─ README.md                        ← プロジェクト説明 / コメント


