# hreed-skills

Hreed のキャリアアドバイザー業務で使う Claude のスキル集です。

| スキル | 内容 |
|---|---|
| [resume-builder](resume-builder/) | 転職者の履歴書・職務経歴書を Hreed の雛形（Excel／Word）に流し込んで作成する |
| [circus-job-match-v3](circus-job-match-v3/) | 書類・面談文字起こしから、circus で受かりやすさ別（安全圏・本命・挑戦）に求人を選び、手数料つきで報告する。候補リスト追加・Drive への求人票格納・LINE／メール文面は追加依頼で対応 |
| [recommendation-letter](recommendation-letter/) | 書類選考前に企業へ送る推薦文（転職者サマリ・強み3つ・推薦コメント）を作成する |
| [circus-register-with-recommendation](circus-register-with-recommendation/) | 書類・面談文字起こしから circus に求職者を登録し、推薦文の作成・入力と PDF 添付まで一続きで行う |

## Claude への追加方法

各スキルのフォルダを、フォルダごと zip にしてアップロードします（zip の中に `スキル名/SKILL.md` が入る形）。

```
zip -r resume-builder.zip resume-builder
```

## 前提・関連スキル

- circus-job-match-v3 と circus-register-with-recommendation は Claude in Chrome で circus にログインできることが前提です
- circus-register-with-recommendation は推薦文の作成に `recommendation-letter` を使います
- resume-builder は Drive 反映に `resume-drive-sync`、circus-job-match-v3 は求人票取り込みに `job-posting-import` を参照します（このリポジトリには未収録）
