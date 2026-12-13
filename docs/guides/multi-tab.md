---
description: 1 つのブラウザで複数タブ・ウィンドウを扱う方法。CDP / BiDi の newTab・getTab と並列操作のパターンをコード例で紹介します。
---

# マルチタブ

1 つのブラウザプロセス内で複数タブ（またはウィンドウ）を扱います。  
CDP デモ: `runTabsAsOne` / `runTabsAsMany` / `runNewTab`。

## Context から newTab（CDP）

```vb
Dim main As CDPContext
Set main = ShSetting01_StartBrowser.StartCDPModeContext
main.navigate "https://google.com"

main.ThisCDPBrowser.newTab "https://example.com"
main.ThisCDPBrowser.newTab "https://bing.com"
```

::: warning 読み込み完了は待ちません
`Url` を指定した `newTab` は、読み込み完了を待たずに**即座に戻ります**。読み込み完了を待ちたい場合は、戻り値の `CDPContext` に対して明示的に `.Wait` を呼んでください（詳細は [`CDPBrowser.newTab`](/api/cdp/CDPBrowser#newtab)）。
:::

## Browser からタブを割り当て（CDP）

```vb
Dim chrome As CDPBrowser
Set chrome = ShSetting01_StartBrowser.StartCDPMode

Dim tab1 As CDPContext, tab2 As CDPContext, tab3 As CDPContext
Set tab1 = chrome.getTab(setMain:=True)
Set tab2 = chrome.newTab(newWindow:=True)
Set tab3 = chrome.newTab(newWindow:=True)

tab1.navigate "https://google.com"
tab2.navigate "https://example.com"
tab3.navigate "https://bing.com"

chrome.CloseBrowser
```

`getTab` / `newTab` で操作対象をメインにするときは **`setMain:=True`** を付けます（reattach 後も同様）。

同じ（似た）URL のタブがいくつも開いていて、それぞれに同じ処理をしたいときは、[`getTabForEach`](/api/cdp/CDPBrowser#gettabforeach) で合うタブをまとめて受け取れます（CDP のみ）。

```vb
Dim t As CDPContext
For Each t In chrome.getTabForEach(Url:="https://example.com/item/", PartialMatch:=True)
    Debug.Print t.jsEval("document.title")
Next
```

## BiDi

```vb
Dim mode As WebDriverBiDiMode
Set mode = ShSetting01_StartBrowser.StartBiDiMode("https://news.google.com/home")

Dim tab As WebDriverBiDiContext
Set tab = mode.getTab("https://news.google.com/", setMain:=True)
tab.navigate "https://example.com"

' 新規
' Set tab = mode.newTab(setMain:=True)

mode.CloseBrowser
```

## クリックで開いたタブ・ウィンドウを捕まえる（CDP）

リンクやボタンのクリックで開いた新しいタブ・ポップアップは、[`CDPContext.PopupCatch`](/api/cdp/CDPContext#popupcatch) で `CDPContext` として受け取れます。前後で `RunCollect_TargetCreated` の記録を始めて、終わらせる必要があります。

```vb
Set t.ThisCDPBrowser.RunCollect_TargetCreated = New Collection   ' 記録を始める
t.getElementByQuery("a[target=_blank]").click
Dim popup As CDPContext
Set popup = t.PopupCatch(5)                                       ' 5 秒以内に開いたものを捕まえる
Set t.ThisCDPBrowser.RunCollect_TargetCreated = Nothing           ' 記録を終わらせる
```

開いた元を自分で指定したい場合（iframe の `FrameId` で絞るなど）は、[`CDPBrowser.getTabForOpenerID`](/api/cdp/CDPBrowser#gettabforopenerid) を使います。一通りの流れは、デモ `Demo_CDP.PopupWindowDemo` で試せます。

## マルチプロファイル（別プロセス）

同じプロファイルでは非同期並列に限界があります。別ユーザ名で起動すると独立インスタンスになります。

```vb
Set e1 = ShSetting01_StartBrowser.StartCDPModeContext
Set e2 = ShSetting01_StartBrowser.StartCDPModeContext(SwitchUser:="CDP2")
```

デモ: `Demo_CDP.demoMultiProfileOperation`

## 関連

- [`CDPBrowser.newTab` / `getTab`](/api/cdp/CDPBrowser)
- [`WebDriverBiDiMode.newTab` / `getTab`](/api/bidi/WebDriverBiDiMode)
- [再接続](/guides/reattach)
