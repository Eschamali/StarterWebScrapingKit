import { defineConfig } from 'vitepress'
import { withMermaid } from 'vitepress-plugin-mermaid'

// GitHub Pages: https://eschamali.github.io/StarterWebScrapingKit/
const domain = 'https://eschamali.github.io'
const base = '/StarterWebScrapingKit/'
const siteUrl = `${domain}${base}` // ➔ 'https://eschamali.github.io/StarterWebScrapingKit/'

export default withMermaid(
  defineConfig({
    title: 'Starter Web Scraping Kit',
    description: 'Excel VBA で CDP / WebDriver BiDi によるブラウザ自動操作',
    lang: 'ja-JP',
    base: base,
    cleanUrls: true,
    lastUpdated: true,
    themeConfig: {
      // 表示テキストを日本語化
      lastUpdated: {
        text: '最終更新日',
        formatOptions: {
          dateStyle: 'full',
          timeStyle: 'short'
        }
      }
    },
    // サイトマップを自動生成！
    sitemap: {
        hostname: siteUrl
    },

    // 旧サイト #page-id リンク切れ対策（ハッシュはサーバーに届かないためクライアントで置換）
    head: [
      // ① 旧サイトのハッシュリダイレクト用スクリプト
      ['script', {}, `
        (function() {
          var hash = window.location.hash;
          var hashMap = {
            "#userform-powershell": "${base}userform/powershell",
          };
          if (hash && hashMap[hash]) {
            window.location.replace(hashMap[hash]);
          }
        })();
      `],

      // ② favicon
      ['link', { rel: 'icon', type: 'image/png', href: `${base}favicon.png` }],

      // ③ Twitter（X）埋め込み用スクリプト
      ['script', { async: '', src: 'https://platform.twitter.com/widgets.js', charset: 'utf-8' }],

      // --- ④ OGP (SNSシェア画像) 設定 ----------------------------------
      ['meta', { property: 'og:image', content: `${siteUrl}browser-control.png` }],
      ['meta', { property: 'og:url', content: siteUrl }], 
      ['meta', { property: 'og:type', content: 'website' }],
      ['meta', { name: 'twitter:card', content: 'summary_large_image' }], // 画像を大きく表示させる指定

      // --- ⑤ Google アナリティクス (GA4) 設定 --------------------------
      ['script', { async: '', src: 'https://www.googletagmanager.com/gtag/js?id=G-5CW3LKTJWH' }],
      ['script', {}, `
        window.dataLayer = window.dataLayer || [];
        function gtag(){dataLayer.push(arguments);}
        gtag('js', new Date());
        gtag('config', 'G-5CW3LKTJWH');
      `]
    ],

    themeConfig: {
      logo: {
        light: '/Logo_Light.png',
        dark: '/Logo_Dark.png',
        alt: 'Starter Web Scraping Kit'
      },
      siteTitle: 'Starter Web Scraping Kit',
      nav: [
        { text: 'はじめに', link: '/intro' },
        { text: 'ガイド', link: '/guides/navigation' },
        { text: 'API', link: '/api/cdp/CDPContext' }
      ],

      sidebar: [
        {
          text: '導入',
          items: [
            { text: '概要', link: '/intro' },
            { text: 'はじめに', link: '/getting-started' },
            { text: 'アーキテクチャ', link: '/concepts/architecture' },
            { text: '設計思想', link: '/concepts/design-philosophy' },
            { text: 'CDP と BiDi', link: '/concepts/cdp-vs-bidi' }
          ]
        },
        {
          text: 'WebSocketモードでの制御について',
          items: [
            { text: '設計思想について', link: '/websocket/design' },
            { text: 'WebSocketモードでできること', link: '/websocket/capabilities' }
          ]
        },
        {
          text: 'WebView2モードでの制御について',
          items: [
            { text: '設計思想について', link: '/webview2/design' },
            { text: 'WebView2モードでできること', link: '/webview2/capabilities' }
          ]
        },
        {
          text: 'ガイド',
          items: [
            { text: 'ページ遷移', link: '/guides/navigation' },
            { text: '要素の取得', link: '/guides/selectors' },
            { text: '入力とクリック', link: '/guides/input' },
            { text: 'JavaScript 実行', link: '/guides/javascript' },
            { text: 'イベント購読', link: '/guides/events' },
            { text: 'ブラウザと VBA の双方向やり取り', link: '/guides/two-way' },
            { text: 'マルチタブ', link: '/guides/multi-tab' },
            { text: 'タイムアウト設定方法について', link: '/guides/timeout' },
            { text: '再接続 (reattach)', link: '/guides/reattach' },
            { text: '低レイヤーBiDi/CDPコマンドについて', link: '/guides/extend-raw-protocol' }
          ]
        },
        {
          text: 'API — CDP',
          items: [
            { text: 'CDPBrowser', link: '/api/cdp/CDPBrowser' },
            { text: 'CDPContext', link: '/api/cdp/CDPContext' },
            { text: 'CDPElement', link: '/api/cdp/CDPElement' }
          ]
        },
        {
          text: 'API — 共通',
          items: [
            { text: 'BrowserCapabilities（起動）', link: '/api/cdp/BrowserCapabilities' },
            { text: 'ReattachOptions（再接続）', link: '/api/cdp/ReattachOptions' },
            { text: 'JsEvalResult（JavaScriptの詳細結果）', link: '/api/cdp/JsEvalResult' }
          ]
        },
        {
          text: 'API — WebDriver BiDi',
          items: [
            { text: 'WebDriverBiDiMode', link: '/api/bidi/WebDriverBiDiMode' },
            { text: 'WebDriverBiDiContext', link: '/api/bidi/WebDriverBiDiContext' },
            { text: 'WebDriverBiDiElement', link: '/api/bidi/WebDriverBiDiElement' }
          ]
        },
        {
          text: 'Puppeteer / Playwright とのコアロジック徹底比較',
          collapsed: true,
          items: [
            { text: '概要と結論', link: '/core-comparison/' },
            { text: 'Transport 層とバッファ管理', link: '/core-comparison/transport' },
            { text: 'ディスパッチとイベント配信', link: '/core-comparison/dispatch' },
            { text: '非同期実行とイベントループ', link: '/core-comparison/async' },
            { text: 'クラス構成の考え方', link: '/core-comparison/classes' },
            { text: '残る差分と、埋まらない差', link: '/core-comparison/gaps' }
          ]
        },
        {
          text: 'VBA 圏での CDP 制御 比較',
          collapsed: true,
          items: [
            { text: '概要と系譜', link: '/vba-comparison/' },
            { text: 'イベント処理と拡張性', link: '/vba-comparison/events' },
            { text: 'マルチタブとセッション管理', link: '/vba-comparison/multi-tab' },
            { text: 'クラス構成とコード生成', link: '/vba-comparison/structure' },
            { text: '使い分けと、分かれ道', link: '/vba-comparison/conclusion' }
          ]
        },
        {
          text: '開発秘話',
          items: [
            { text: 'このツールの誕生秘話', link: '/stories/DevHistory/birth-story' },
            { text: 'BiDi 登場秘話', link: '/stories/DevHistory/bidi-story' },
            { text: 'BiDi 登場秘話・その後', link: '/stories/DevHistory/bidi-story2' },
            { text: 'WebView2 登場秘話', link: '/stories/DevHistory/webview2-story' },
            { text: 'GetTcpTable 秘話', link: '/stories/DevHistory/gettcptable-story' }
          ]
        },
        {
          text: '技術資料',
          items: [
            { text: 'はじめに', link: '/stories/DebugRouteTech/' },
            { text: 'ブラウザの探し方', link: '/stories/DebugRouteTech/TheBeginningOfEverything' },
            { text: 'Pipe 経路', link: '/stories/DebugRouteTech/pipe-tech' },
            { text: 'WebSocket 経路', link: '/stories/DebugRouteTech/websocket-tech' },
            { text: 'WebSocket 経路・その後', link: '/stories/DebugRouteTech/websocket-tech2' },
            { text: 'WebView2 経路', link: '/stories/DebugRouteTech/webview2-tech' },
            { text: 'WebView2 経路・クラッシュをなくすまで', link: '/stories/DebugRouteTech/webview2-tech2' },
            { text: 'ポリシーの壁', link: '/stories/DebugRouteTech/Policy' },
            { text: 'ポリシーの壁 2（PAD と chrome.debugger）', link: '/stories/DebugRouteTech/Policy2' },
            { text: 'Web とローカルの双方向やり取り', link: '/stories/DebugRouteTech/Two-wayInteractionStory' }
          ]
        },
        {
          text: 'UserForm × モダンブラウザ',
          items: [
            { text: 'はじめに', link: '/userform/intro' },
            { text: 'Lv.1 Edge 埋め込み', link: '/userform/edge' },
            { text: 'Lv.10 PowerShell 経由', link: '/userform/powershell' },
            { text: 'Lv.99 Excel 単体', link: '/userform/vba-only' },
            { text: '総括・比較', link: '/userform/summary' }
          ]
        },
        {
          text: 'Excelの限界突破',
          items: [
            { text: 'ExcelVBAの限界突破', link: '/breakthrough/' },
            { text: 'からくり', link: '/breakthrough/mechanism' },
            { text: 'Officeスクリプト', link: '/breakthrough/office-scripts' },
            { text: 'インタラクティブ キャンバス', link: '/breakthrough/interactive-canvas' }
          ]
        }
      ],

      search: {
        provider: 'local',
        options: {
          translations: {
            button: { buttonText: '検索', buttonAriaLabel: '検索' },
            modal: {
              noResultsText: '結果がありません',
              resetButtonTitle: 'クリア',
              footer: { selectText: '選択', navigateText: '移動', closeText: '閉じる' }
            }
          }
        }
      },

      socialLinks: [
        { icon: 'github', link: 'https://github.com/Eschamali/StarterWebScrapingKit' }
      ],

      footer: {
        message: 'Excel VBA × CDP / WebDriver BiDi',
        copyright: 'Copyright © 2026 エスカマリ'
      },

      outline: { label: 'このページ', level: [2, 3] },
      docFooter: { prev: '前へ', next: '次へ' },
      returnToTopLabel: 'トップへ戻る',
      sidebarMenuLabel: 'メニュー',
      darkModeSwitchLabel: '外観',
      lightModeSwitchTitle: 'ライトモード',
      darkModeSwitchTitle: 'ダークモード'
    },

    markdown: {
      theme: { light: 'github-light', dark: 'github-dark' },
      languages: ['vb', 'bash', 'json', 'javascript', 'typescript', 'powershell', 'text']
    },

    // vitepress-plugin-mermaid
    mermaid: {
      // light 用。dark はプラグイン側で自動切替
    }
  })
)
