---
name: office-script-via-vba
description: CDP経由でExcel内部のOffice.js(beta含む)・コードエディター・interactive-canvasを操作/UI注入するときに使う。workbook.dashboards(キャンバス)、dataBindings / getDataBindingValue / dataBindingKeyChanged、gridFoils、valuesAsJson、excel.html の設定差し替えなど。
---

# 実行指示
仕様・前提・注意事項は ReadMe にだけ書いてある。作業の前に、下の該当する ReadMe を読むこと。
ここには中身を書き写さない (ReadMe が正)。

| やりたいこと | 読む ReadMe (ex-OfficeJs ブランチ) |
|---|---|
| 全体像・コードエディターへの接続 | `Extensions/MainUnit/CDP/OfficeAddinViaVBA/ReadMe.md` |
| キャンバス (`workbook.dashboards`)・データ連携・CSP・生存確認 | `…/OfficeAddinViaVBA/DashboardClass/ReadMe.md` |
| Copilot の虹色の枠 (`gridFoils`) | `…/OfficeAddinViaVBA/CopilotPerformanceEmu/ReadMe.md` |
| JSON → Entity (`valuesAsJson`) | `…/OfficeAddinViaVBA/ReadyFunction-ENTITY/ReadMe.md` |

* ファイルが見つからなければ、ブランチが違う可能性がある (`git show ex-OfficeJs:<パス>` で読める)
* beta の API は変わりうる。ReadMe の確認日付より実機の挙動を優先し、食い違いはユーザーに伝える

## 併用スキル
* CDP操作：`chrome-devtools-mcp`（接続や `evaluate_script` 用）
* 画面UI生成：`modern-web-guidance`（HTML/CSS/JS作成時）
