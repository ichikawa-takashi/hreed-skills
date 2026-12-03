# hreed-skills

Hreed のキャリアアドバイザー業務で使う Claude のスキル集です。

| スキル | 内容 |
|---|---|
| [resume-builder](resume-builder/) | 転職者の履歴書・職務経歴書を Hreed の雛形（Excel／Word）に流し込んで作成する |
| [circus-job-match-v3](circus-job-match-v3/) | 書類・面談文字起こしから、circus で受かる見込み50%以上の求人を選んでリンク付きで報告する |
| [recommendation-letter](recommendation-letter/) | 書類選考前に企業へ送る推薦文（転職者サマリ・強み3つ・推薦コメント）を作成する |

## Claude への追加方法

各スキルのフォルダを、フォルダごと zip にしてアップロードします（zip の中に `スキル名/SKILL.md` が入る形）。

```
zip -r resume-builder.zip resume-builder
```

## 前提・関連スキル

- circus-job-match-v3 は Claude in Chrome で circus にログインできることが前提です
- resume-builder は Drive 反映に `resume-drive-sync`、circus-job-match-v3 は求人票取り込みに `job-posting-import` を参照します（このリポジトリには未収録）
