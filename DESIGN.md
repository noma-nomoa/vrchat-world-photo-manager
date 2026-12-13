# DESIGN

## お知らせモーダル（v3.0.0）

### 目的と範囲

- やること: v3.0.0 に更新した人の最初の起動で、「デザインがふえた」「ワールド一覧ができた」の 2 点を、文とスクリーンショットで 1 回だけ伝える。
- やらないこと: バージョン番号の変更、README・リリースノートの更新、`src/index.css` / `src/index.html` の変更、各案の CSS（`src/ui-next.css` など）への追記、新しい IPC の追加、スクリーンショットの撮影（呼び出し元が行う）。

### 確定した判断

| 項目 | 判断 | 理由 |
| --- | --- | --- |
| 画面構成 | 2 ページ（1: デザイン / 2: ワールド一覧）。左に画像、右に文と操作 | 最小の高さ 620px でも画像を幅 660px で見せられる。1 画面に 2 枚並べると画像が半分になる |
| デザインの試し方 | モーダルの中のボタンで、その場で切り替える（`applyUiSkin` を呼ぶ） | 標準がランタンに変わるので、従来のデザインに 1 回で戻れる出口をその場に置く |
| 画像の切り替え | デザインのボタンを押すと、左の画像もそのデザインの見本に替わる | モーダルが画面をおおうので、実画面だけでは全体の見た目が分からない |
| ワールド一覧への行き先 | 2 ページ目の右に「ワールド一覧を見る」（押すと閉じてワールド一覧を開く） | 読んだ直後に新機能へ入れる |
| 閉じ方 | 右上の ×、Esc、背景クリック、2 ページ目の「閉じる」 | 既存の `sub-modal` と同じ動きにそろえる |
| 見たことの記録 | 閉じたときではなく、表示したときに記録する | 途中で終了しても 2 回出さない |
| もう一度見る手段 | 設定 > デザインの節に「v3.0.0 のお知らせを見る」を置く | Esc や背景クリックで閉じやすいので、戻れる場所を用意する。この節は `renderer.js` が組み立てているので `index.html` を触らずに済む |
| 動き | ページ送りも画像の切り替えも即時。アニメーションを足さない | 新デザインの「浮かせない・光らせない・ぼかさない」と、動きを減らす設定の両方を満たす |
| 表示の条件 | お知らせの ID（定数）で判定。アプリのバージョン番号は見ない | package.json は 2.5.4 のままでも動く |

### 表示の判定

- 定数（`src/renderer.js`、ほかの `*_STORAGE_KEY` の近く）
  - `WHATS_NEW_ID = '3.0.0'`
  - `WHATS_NEW_SEEN_STORAGE_KEY = 'vrchat-world-photo-manager-whats-new-seen'`（値は最後に見たお知らせの ID）
  - `WHATS_NEW_IMAGE_BASE = '../img/whats-new/3.0.0'`
- 呼ぶ場所: `bootstrapRenderer` の最後（`finishAppInitialization` の後）。`initializeApp` が成功したときだけ。
- 流れ（`maybeShowWhatsNewOnStartup`）
  1. 保存されている ID が `WHATS_NEW_ID` と同じ → 何もしない。localStorage が読めないときも何もしない。
  2. 初期化が失敗した、または写真の枚数が分からない → 何もしない。記録もしない（次の起動でやり直す）。
  3. 枚数が 0 → 記録だけして、表示しない。
  4. 枚数が 1 以上 → ほかのモーダル（`.sub-modal:not(.hidden)`、写真詳細）が開いていなければ、記録してから開く。開いていたら何もしない（次の起動でやり直す）。
- 写真の枚数は、起動時に読み込み済みの年月一覧のデータ（年ごとの枚数の合計）から取る。
- 設定から開いたときは、記録を読み書きしない。

### 画面構成と DOM

`ensureWhatsNewModal` が 1 回だけ作り、`document.body` に足す。

```
div#whats-new-modal.sub-modal.hidden
  div.sub-modal-backdrop
  div.sub-modal-content.whats-new-content   role="dialog" aria-modal="true" aria-labelledby="whats-new-label"
    button.sub-modal-close                  aria-label="お知らせを閉じる"（中は span.material-symbols-outlined「close」）
    div.whats-new-header
      p#whats-new-label.whats-new-kicker    「v3.0.0 のお知らせ」
    div.sub-modal-body.whats-new-body
      section.whats-new-page[data-whats-new-page="designs"]
        div.whats-new-shot                  role="img" aria-label="写真一覧の画面の見本"
          img.whats-new-shot-image[data-whats-new-skin="<id>"] × 6（alt=""。選択中の 1 枚以外は hidden）
        div.whats-new-text
          h3.whats-new-title                tabindex="-1"
          p.whats-new-lead
          div.whats-new-skin-options        role="group" aria-label="デザイン"
            button.settings-font-option-button.whats-new-skin-option[data-whats-new-skin="<id>"] × 6（aria-pressed）
          p.whats-new-note
      section.whats-new-page[data-whats-new-page="worlds"]（最初は hidden）
        div.whats-new-shot                  role="img" aria-label="ワールド一覧の画面の見本"
          img.whats-new-shot-image          alt=""
        div.whats-new-text
          h3.whats-new-title                tabindex="-1"
          p.whats-new-lead
          ul.whats-new-points > li × 3
          button.primary-link-button.whats-new-open-worlds
          p.whats-new-note
    div.whats-new-footer
      p.whats-new-step[data-i18n-ignore]    「1 / 2」「2 / 2」
      div.whats-new-nav
        button.small-action-button.secondary.whats-new-prev   「戻る」（1 ページ目は hidden）
        button.whats-new-next               1 ページ目「次へ」（primary-link-button）/ 2 ページ目「閉じる」（small-action-button secondary）
```

- デザインのボタンの並びと ID は設定と同じ: `legacy` / `next` / `hc` / `noir` / `chocomint` / `soda`（`UI_SKIN_*` の値）。表示名も設定と同じ文字列を使う。
- 文は 1 要素に 1 つのテキストノードで入れる（途中に `span` や `b` をはさまない）。辞書がテキストノード全体をキーにして訳すため。
- 画像に `alt` は使わず、枠の `aria-label` に書く。`alt` は自動で訳されない（訳されるのは `aria-label` / `title` / `placeholder` / `label`）。

### 状態と挙動

- 状態: `whatsNewPageIndex`（0 か 1）、閉じたあとにフォーカスを戻す要素。選択中のデザインは持たず、`readSavedUiSkin()` から読む。
- 開く（`openWhatsNewModal`）
  - 1 ページ目に戻す。今の言語（`window.WorldShotI18n.getLanguage()`）で全画像の `src` を入れ直す。
  - `readSavedUiSkin()` でボタンと画像を合わせる。開いただけでは `applyUiSkin` を呼ばない（デザインの保存値を書きかえない）。
  - `openSubModalElement` で開き、フォーカスを「次へ」に置く。
- デザインのボタン: `applyUiSkin(id)` → `syncWhatsNewSkinUi(id)`（`aria-pressed` と `is-active`、画像の `hidden` を切り替える）。ページは変えず、フォーカスも押したボタンのまま。
- ページ送り（`setWhatsNewPage`）: `section` の `hidden`、「1 / 2」、フッターのボタンを切り替え、移った先の `h3` にフォーカスを移す。
- 「ワールド一覧を見る」: モーダルを閉じてから、サイドバーの「ワールド一覧」を押したときと同じ処理を呼ぶ。
- 設定の「v3.0.0 のお知らせを見る」: 設定を閉じてから開く（重ねない）。`ensureSettingsUiSkinSection` で、デザインのボタン群の下に `small-action-button secondary` を 1 つ足す。
- 画像が読めないとき: その言語で失敗したら `ja` を 1 回だけ試す。それも失敗したら枠に `is-missing` を付け、枠だけ残す。

### キーボードと読み上げ

| 操作 | 動き |
| --- | --- |
| Esc | 閉じる。`bindGlobalDocumentInteractions` の Esc の並びで、ドロップダウンの判定の直後に入れる |
| ← / → | 前 / 次のページ。端では何もしない |
| Tab / Shift+Tab | モーダルの中だけを回る（先頭と末尾でつなぐ） |
| Enter / Space | フォーカス中のボタンを押す（標準の動き） |

- ← / → で後ろの写真の選択が動かないように、写真一覧の矢印キーの条件（`trackedFolderModal` などを並べている箇所）にこのモーダルを足す。
- 閉じたら、開く前にフォーカスがあった要素に戻す（無くなっていれば何もしない）。
- 役割と名前: ダイアログの名前は「v3.0.0 のお知らせ」、各ページの見出しは `h3`、デザインのボタンは `aria-pressed`。「1 / 2」には `aria-live="polite"` を付ける。
- `h3` はフォーカスの輪郭を出さない（`outline: none`）。ボタンのフォーカス表示は既存のまま。

### 寸法

- モーダル: 幅 `min(1040px, 100vw - 48px)`、最大の高さ `100vh - 40px`。縦に「見出し行 / 本体 / フッター」の 3 段。スクロールするのは本体だけで、フッターは常に見える。
- ページ: 2 列のグリッド `minmax(0, 1fr) 300px`、間隔 24px、上ぞろえ。
- 画像の枠: 縦横比 16:10、幅は列いっぱい（幅 1040px のとき 660 × 412px）。`object-fit: cover`、線 1px、角は `var(--radius-md)`、地は `var(--surface-soft)`。
- 余白: 見出し行は上 20px・左 28px・右 64px（× の分）。本体は 12px 28px 16px。フッターは 12px 28px 16px で、上に線 1px。
- 文字: 見出し行 12px 太字、ページの見出し 22px / 行間 1.3、本文 14px / 1.6、箇条書き 13px / 1.6、注記 12px / 1.5。ボタンは高さ 36px 以上、13px。
- デザインのボタン: 2 列 × 3 行、間隔 8px。ボタンの中は折り返してよい。
- 幅 1100px・高さ 620px のとき: モーダルは 1040 × 約 550px で、スクロールなしで収まる。これより低いときは本体が縦にスクロールする。幅が 900px 未満なら 1 列（画像が上、最大幅 560px）。
- あふれ対策: 文には高さの固定・`white-space: nowrap`・省略記号を使わない。`overflow-wrap: anywhere` を付ける。

### CSS

- 新規 `src/whats-new.css`: 構造と従来デザインの見た目。`initializeRendererUi` の `world-cards.css` の行の隣で `appendUiSkinStylesheetLink('whats-new-stylesheet', './whats-new.css')` として読み込む。
- 色・線・角は従来の変数（`--text-0` / `--text-2` / `--line` / `--surface-soft` / `--accent` / `--radius-md`）だけで書く。新デザインでは `src/ui-skin-common.css` がこれらを `--skin-*` に向け直すので、そのまま各案の見た目になる。ボタンと `h3` も `.sub-modal` の共通の規則で付く。
- 新デザイン向けの直しが要るときだけ、`src/ui-skin-common.css` に節を 1 つ足す。各案の CSS には書かない。
- 流用するクラス（`settings-font-option-button` / `small-action-button` / `primary-link-button`）の従来デザインの見た目が設定画面の外で効かないときは、`src/whats-new.css` に `body:not([data-ui])` で書く。
- `.sub-modal-content` の幅や余白が `index.css` の `!important` に負けるときだけ、`#whats-new-modal` を付けて詳細度を上げる。
- ホバーで変えるのは地と線の色だけ。`transform` / `box-shadow` / `filter` / `backdrop-filter` は書かない。

### 関数の分け方（`src/renderer.js`）

| 関数 | 役割 |
| --- | --- |
| `readWhatsNewSeenId` / `markWhatsNewSeen` | localStorage の読み書き（失敗は握りつぶす） |
| `maybeShowWhatsNewOnStartup` | 起動時の判定（上の流れ） |
| `ensureWhatsNewModal` | DOM を 1 回だけ作り、イベントをつなぐ。閉じる操作は `bindSubModalCloseTriggers` |
| `openWhatsNewModal` / `closeWhatsNewModal` | 開閉。`openSubModalElement` / `closeSubModalElement` を使う |
| `setWhatsNewPage` | ページの切り替えとフッターの更新 |
| `syncWhatsNewSkinUi` | デザインのボタンと画像を合わせる |
| `handleWhatsNewKeydown` | ← / → と Tab の折り返し（モーダルの要素に付ける） |
| `openWorldListFromWhatsNew` | 閉じてワールド一覧を開く |

- `applyUiSkin` と `syncUiSkinOptionButtons` は変えない。
- `src/renderer.js` は BOM 付き UTF-8・CRLF のまま。コメントにアポストロフィを書かない。

### 文言（日本語をキーにして `src/i18n.js` の en / ko に足す）

| 場所 | 日本語 | English | 한국어 |
| --- | --- | --- | --- |
| 見出し行 | v3.0.0 のお知らせ | New in v3.0.0 | v3.0.0 업데이트 안내 |
| × の名前 | お知らせを閉じる | Close announcement | 안내 닫기 |
| 1 見出し | デザインがふえました！ | New designs! | 새 디자인이 추가되었습니다! |
| 1 本文 | あたらしいデザインを 5 つ追加しました。ボタンを押すと、その場で切り替わります。 | Five new designs have been added. Select a button to switch right away. | 새 디자인 5종을 추가했습니다. 버튼을 누르면 바로 바뀝니다. |
| 1 注記 | はじめはランタンになっています。ライト表示は従来のデザインだけです。あとから「設定 > デザイン」でも変えられます。 | The app now opens in Lantern. Light mode is available only in the classic design. You can change the design later in Settings > Design. | 처음에는 랜턴으로 표시됩니다. 라이트 모드는 기존 디자인에서만 쓸 수 있습니다. 나중에 설정 > 디자인에서도 바꿀 수 있습니다. |
| 1 画像の名前 | 写真一覧の画面の見本 | Preview of the photo list | 사진 목록 화면 미리보기 |
| 2 見出し | ワールド一覧ができました | Browse by world | 월드 목록이 생겼습니다 |
| 2 本文 | 撮ったワールドがカードでならびます。カードを押すと、そのワールドの写真がひらきます。 | Every world you have photographed appears as a card. Select a card to open the photos from that world. | 사진을 찍은 월드가 카드로 표시됩니다. 카드를 누르면 그 월드의 사진이 열립니다. |
| 2 箇条書き 1 | 上の検索で、ワールド名からしぼりこめます | Filter by world name with the search box at the top | 위쪽 검색으로 월드 이름을 좁혀 볼 수 있습니다 |
| 2 箇条書き 2 | 枚数順・名前順・日付順でならべかえられます | Sort by count, name, or date | 장수순·이름순·날짜순으로 정렬할 수 있습니다 |
| 2 箇条書き 3 | マウスの戻るボタンで一覧にもどれます | Return to the list with the mouse back button | 마우스의 뒤로 버튼으로 목록에 돌아갈 수 있습니다 |
| 2 ボタン | ワールド一覧を見る | Open Worlds | 월드 목록 보기 |
| 2 注記 | いつでもサイドバーの「ワールド一覧」からひらけます。 | You can open it anytime from Worlds in the sidebar. | 사이드바의 월드 목록에서 언제든 열 수 있습니다. |
| 2 画像の名前 | ワールド一覧の画面の見本 | Preview of the world list | 월드 목록 화면 미리보기 |
| フッター | 次へ | Next | 다음 |
| フッター | 戻る | Back | 이전 |
| 設定のボタン | v3.0.0 のお知らせを見る | View the v3.0.0 announcement | v3.0.0 업데이트 안내 보기 |

- 既存のキーをそのまま使うもの（足さない）: 閉じる、デザイン、従来のデザイン、トランジット、ランタン、ノワール、チョコミント、ソーダ。
- 韓国語の「枚数順・名前順・日付順」「ワールド一覧」は、辞書にある既存の訳語に合わせて置きかえる。
- 英語の文にアポストロフィを入れない（上の表は入れていない）。

### スクリーンショット

- 置き場所: `img/whats-new/3.0.0/<ja|en|ko>/<名前>.jpg`。1 言語 7 枚、合計 21 枚。`forge.config.js` の除外リストには入れない（変更なしで同梱される）。
- 共通の撮り方
  - ウィンドウの中身を 1120 × 700（CSS px、拡大率 100%）にして、中身全体を撮る。切り出しなし。OS のタイトルバーは入れない。
  - JPEG・品質 80・1120 × 700px のまま保存。1 枚 200KB 以下が目安。
  - 状態: ダーク、背景画像なし、表示サイズは標準、選択なし、トーストや進行表示なし、スクロールは一番上、マウスはウィンドウの外。
  - 3 言語とも同じデータ・同じ状態で、言語だけ変える。
- 写すもの

| 名前 | 画面 | デザイン | 状態 |
| --- | --- | --- | --- |
| `design-legacy.jpg` | 写真一覧 | 従来のデザイン（ダーク） | 年月一覧で最新の年をひらき、写真が 12 枚以上ある月を選ぶ。写真が画面の下端まで埋まること |
| `design-next.jpg` | 同上 | トランジット | 同じ月・同じ状態 |
| `design-hc.jpg` | 同上 | ランタン | 同上 |
| `design-noir.jpg` | 同上 | ノワール | 同上 |
| `design-chocomint.jpg` | 同上 | チョコミント | 同上 |
| `design-soda.jpg` | 同上 | ソーダ | 同上 |
| `worlds.jpg` | ワールド一覧（すべてのワールド） | ランタン | 枚数順、検索は空。カードが 12 枚以上で、見えているカードすべてに画像があること |

- デザインの 6 枚は、デザイン以外を 1 つも変えずに撮る（切り替えたときに同じ画面の色ちがいに見えるようにする）。
- `worlds.jpg` はランタンの 1 種類だけにする（全デザイン分は作らない。枚数を 21 枚に抑えるため）。

### 確認すること

- 6 デザイン × 3 言語に、従来デザインのライトを加えた組み合わせで、幅 1100 × 高さ 620 と最大化の両方を見る。文が切れない・重ならない・はみ出さない。
- 更新した人（写真あり）で 1 回だけ出る。新規（写真 0 枚）では出ず、そのあと写真を入れても出ない。
- デザインのボタンで実画面・ボタン・画像がそろって変わる。設定のデザインの選択とも一致する。
- モーダルを開いたまま ← / → を押しても、後ろの写真の選択が動かない。
- `npm.cmd run check`（i18n の監査を含む）が通る。

### 実装時に確かめること

- `showWorldCardView()` だけではサイドバーが「ワールド一覧」の表示に切り替わらない可能性がある。サイドバーの「ワールド一覧」ボタンが呼んでいる処理を使う。
- 写真の総数を取れる既存のデータ（年月一覧の枚数）の変数名と、`initializeApp` の成否の取り方。
- 2 ページ目の注記の「サイドバーの「ワールド一覧」」が、実際のボタンの場所と名前に合っているか。

### 実装して分かったこと（2026-11-12）

- ウィンドウの最小サイズは 1200 × 760（中身は約 1184 × 721）。この大きさでモーダルは 1040 × 544 になり、6 デザイン × 日英韓のどれでもスクロールなしで収まった。上の「幅 1100・高さ 620」は設計時の想定で、実際には起こらない。
- スクリーンショットは、中身 1120 × 700 のウィンドウを作れないので、中身 1280 × 800（同じ 16:10）で撮って 1120 × 700 に縮めている。
- スクリーンショット 21 枚は確定（2026-11-12 にユーザーが承認）。写真の枠は、撮影用に描いた風景風の絵（空・丘・太陽の色の面）。実際の写真は使わない。
- 韓国語は単語の途中で改行されるので、モーダルの文に `word-break: keep-all` を付けた（`html[lang="ko"]` のときだけ）。
- 新デザインのページ見出しは、共通の規則で各案の見出しの大きさになる（トランジット 30px、ほかは 24px）。韓国語は 2 行になることがあるが収まる。

### 未決事項

1. （解決済み）韓国語の文言は、母語話者の確認なしで出す（2026-11-12 に決定）。
2. `DESIGN.md` は CLAUDE.md で「新デザインの方針を書く場所」とされているが、今はこの節だけ。方針の節をあとで足すかどうか。

### 解決済み（2026-11-12）

- スクリーンショットに写すもの: 写真の枠には撮影用に描いた風景風の絵を入れる（`test_pic` の写真やアバターの写った写真は使わない）。ワールド名と作者名は撮影用の架空のもの。公式サムネイルは写さない。
- 新デザインは 5 つとも採用済みで、起動時の標準はランタン（CLAUDE.md の「新デザイン」の節のとおり）。お知らせの文はこの前提で確定。

## MCP サーバー

状態: 2026-12-07 に未決事項 3 つを推奨どおりに決定（下の「決定済み」）。段階 1〜4 を実装済み（未コミット・未公開）。段階 5（Claude Desktop）は未着手。

実装で決めたこと（2026-12-07）:
- 設定画面の切り替えは、既存の「フォント」と同じ選択ボタン（オフ／オン、許可しない／許可する）。見た目は `src/mcp-settings.css`（全デザイン共通。色は周りの文字色から取る）。節は「データ管理」の上。
- ツールの一覧はクライアントが接続時に覚えるので、「変更を許可」を切り替えたあとは AI クライアント側で接続し直す（画面の注記に書いた）。`listChanged` の通知は使わない。
- ラベルを足すとき、同じ名前のラベルが既にあればその名前と色を使う（`replacePhotoTags` は色も上書きするため）。
- ワールドの名前・作者名・説明文は AI から変えられない（2026-12-12 に決定）。書き込みのツールはお気に入り・メモ・ラベルの 3 つだけで、引数にワールドの項目を持たない。単体テストと smoke テストで、書き込みのあとにワールドの情報が変わっていないことを確かめている。
- ファイル名とプリントのノートは、AI に渡すデータ（`buildMcpLibrarySnapshot`）の時点で入れない（2026-12-12 に決定）。検索の照合にも使わない。
- お気に入りの変更は、存在しない写真 ID が 1 つでも混じっていれば何も変えない。メモは 10,000 字まで、ラベル名は 100 字まで。
- 画面への反映は `mcp-data-changed`（変更後の写真）で送り、画面は `syncBatchPhotoUpdates` で反映する。写真詳細は、変わった写真を表示しているときだけ描き直す。
- 実際の AI クライアント（Claude Code）からの接続は、この PC に CLI が無いため未確認。HTTP の手順は smoke テストで確認した。

### 目的と範囲

- やること: AI クライアント（まず Claude Code）から、写真とワールドの情報を検索・集計できるようにする。あとの段階で、メモ・ラベル・お気に入りの変更も許可制で入れる。
- やらないこと: 写真の削除・取り込み・フォルダー登録・ワールド名／作者名／説明文の変更・バックアップ／復元・画像編集を AI から行うこと。写真の画像・ファイルパス・ファイル名・プリントのノートを渡すこと。アプリを AI クライアントから自動で起動すること。`src/db.js` のスキーマ変更。単一インスタンス制御の追加。ヒューズの変更。

### 確定した判断

| 項目 | 判断 | 理由 |
| --- | --- | --- |
| 接続方式 | アプリの起動中だけ、メインプロセスが `127.0.0.1` で Streamable HTTP を待ち受ける（`POST /mcp`） | DB を触るのが 1 プロセスのままで、WAL の競合・旧版との同時起動・版ごとに変わるインストール先の問題がどれも起きない。変更を画面にすぐ反映できる |
| stdio（exe に `--mcp`） | 初版では作らない。Claude Desktop 対応の段階で「HTTP へ中継するだけ」の形を検証する | GUI の exe と Squirrel の起動用 exe が標準入出力をそのまま通すか未確認。DB を開く 2 つ目のプロセスを作りたくない |
| 応答の形 | POST 1 回に JSON 1 個で返す。SSE・セッション・サーバー発の通知は使わない。`GET /mcp` は 405 | ツール呼び出しだけなら不要。実装が小さくなる |
| 依存パッケージ | 足さない。`node:http` と自前の JSON-RPC 処理で書く | 公式 SDK は express・zod など多数を連れてきて、配布サイズと監査の対象が増える。必要なメソッドは 5 つだけ |
| 既定 | オフ。設定で有効にしたときだけ待ち受ける | PRODUCT.md の「標準で安全」 |
| 設定の保存先 | `preferences.json` ではなく、同じフォルダーの `mcp-settings.json`（`enabled` / `allowWrite` / `port` / `token`） | `preferences.json` はバックアップにそのまま入り、復元で書き戻される。トークンをバックアップに残さず、復元でオン／オフが変わらないようにする（2026-12-07 の実装時に変更） |
| ポート | 固定 `47813`（`mcp-settings.json` の `port` で変更可。画面に入力欄は置かない） | クライアント側の設定を貼り直さずに済む |
| トークン | 必須。初めて有効にしたときに 32 バイトの乱数（base64url）を作り、`Authorization: Bearer` で照合する | ローカルでも、ほかのプロセスやブラウザーのページから届く |
| 書き込み | 読み取りとは別の許可（既定オフ）。アプリ側の確認ダイアログは出さない | 確認は AI クライアントのツール許可に任せる。裏にあるアプリのダイアログは気づかれず、呼び出しが止まる |
| 画像・パス・ファイル名・プリントのノート | 渡さない（2026-12-12 にファイル名とプリントのノートも外した） | パスには Windows のユーザー名が入る。画像には他人のアバターが写る。プリントのノートは他のプレイヤーが書いた文のことがある。撮影者の名前はアプリが保存していないので、もともと渡せない |
| データの取り方 | 既存の `photoDb` の関数で行を取り、JS で絞り込む。SQL は足さない | `buildWorldSidebarData` と同じやり方。`db.js` を触らずに済む |

### 構成とファイル

| ファイル | 役割 |
| --- | --- |
| `src/mcp-protocol.js`（新規） | JSON-RPC の受け付けと MCP のメソッド: `initialize` / `notifications/initialized` / `ping` / `tools/list` / `tools/call`。Electron と http に依存しない |
| `src/mcp-http-server.js`（新規） | `node:http` の待ち受け、認証、Host / Origin の検査、開始・停止、状態（`listening` / `stopped` / `port-in-use`） |
| `src/mcp-tools.js`（新規） | ツールの定義（名前・説明・`inputSchema`・`annotations`・処理）と引数の検査 |
| `src/mcp-library-query.js`（新規） | 行の配列を受けて絞り込み・集計する純粋な関数 |
| `src/index.js` | 配線だけ: DB 初期化のあとに開始、終了時に停止、IPC 4 つ（`get-mcp-settings` / `update-mcp-settings` / `regenerate-mcp-token` / `copy-mcp-connection-command`）、設定ファイル `mcp-settings.json` の読み書き。トークンは画面へ渡さず、コピーもメインプロセスで行う |
| `src/preload.js` | 上の IPC 3 つと、変更通知 `mcp-data-changed` の受け口 |
| `src/renderer.js` | 設定の節（`ensureSettingsMcpSection`）と、変更通知を受けたときの再読み込み |

- ツールの処理は `photoDb` を呼ぶたびに取り直す（開始時の参照を持ち続けない）。DB の初期化や復元で差し替わるため。復元・初期化の最中は「処理中」のエラーを返す。
- ツールの説明とエラー文は英語で固定する（読むのは AI。画面の辞書には入れない）。
- 同じアプリを 2 つ起動したとき、あとから起動した方は待ち受けに失敗し、設定に「ポートが使われている」と出すだけにする。

### 安全性

- 待ち受けは `127.0.0.1` だけ（`0.0.0.0` や `localhost` 名では待ち受けない）。
- 要求の検査（順に）: パスが `/mcp` → `Origin` ヘッダーがあれば 403 → `Host` が `127.0.0.1:<port>` か `localhost:<port>` 以外は 403 → トークン不一致は 401（`crypto.timingSafeEqual`）→ 本文は 1MB まで。
- アプリは外部へ何も送らない（待ち受けるだけ）。ただし AI クライアントに返した内容は、その AI サービスへ送られる。設定の説明にこの 1 文を必ず出す。
- メモやワールドの説明文は他人が書いた文を含む。AI がその文に従って書き込む恐れがあるので、書き込みの範囲はメモ・ラベル・お気に入りに限り、消す操作は作らない。
- ログにトークンと本文を書かない。

### ツール（名前と引数は英語。返すのは JSON を 1 つ入れた `text`）

読み取り（`readOnlyHint: true`）

| 名前 | 引数 | 返す内容 |
| --- | --- | --- |
| `get_library_summary` | なし | 写真の総数、ワールド数、お気に入り数、最初と最後の撮影日、年ごとの枚数、ラベルの一覧 |
| `list_worlds` | `query?` `dateFrom?` `dateTo?` `sort?`（`count` / `name` / `date`）`limit?`（既定 50、最大 200）`offset?` | `total` と、ワールドごとの `worldId` `worldName` `authorName` `photoCount` `dayCount`（撮った日数）`firstDate` `latestDate`。期間を渡すと、その期間の写真だけで数える |
| `search_photos` | `query?` `worldId?` `dateFrom?` `dateTo?` `favorite?` `labels?`（すべて含む）`hasMemo?` `orientation?` `sort?`（`newest` / `oldest`）`limit?` `offset?` | `total` と、写真ごとの `id` `takenAt` `worldId` `worldName` `isFavorite` `labels` `memo`（200 字まで）`width` `height` |
| `get_photo` | `photoId` | 上に加えて、メモの全文、`worldUrl`、ワールドの作者名・説明・タグ |
| `get_world` | `worldId` | 公式の名前・作者名・説明・タグ・URL、枚数、最初と最後の撮影日、月ごとの枚数 |

書き込み（「変更を許可」がオンのときだけ `tools/list` に出す）

| 名前 | 引数 | 返す内容 |
| --- | --- | --- |
| `set_photo_favorite` | `photoIds`（最大 100）`isFavorite` | 変更した写真の `id` と状態 |
| `set_photo_memo` | `photoId` `memoText` | 新しいメモと、上書き前のメモ（`previousMemo`。元に戻せるように） |
| `update_photo_labels` | `photoId` `add?` `remove?` | 変更後のラベル。中では今のラベルから計算して `replacePhotoTags` を呼ぶ |

- 日付は `YYYY-MM-DD`。`group_date` は `YYYY/MM/DD` で保存されているので、AI に渡すデータを作る時点（`buildMcpLibrarySnapshot` の `toMcpDate`）でハイフン区切りに直してから比べる（2026-12-12 に実データで不一致が見つかり修正。`takenAt` は保存どおりのスラッシュ区切りのまま）。`query` の照合は写真の検索と同じ（全角・半角と大文字・小文字を区別しない）で、対象はワールド名・World ID・メモ・ラベル（ファイル名では探せない）。
- `list_worlds` の説明に「数えているのは写真で、訪問の回数ではない」と書く（アプリは訪問を記録していない）。
- ワールドの名前の決め方は `buildWorldSidebarData` と同じ（手入力 → 写真の値 → 公式名）。ワールド情報は 1 回の呼び出しの中でワールドごとに 1 回だけ引く（`createPhotoCatalogExportRows` のように行ごとに引かない）。
- 書き込みが成功したら `mcp-data-changed`（写真の ID の配列）を画面へ送り、画面は開いている一覧と写真詳細を取り直す。

### 設定画面

設定に節「AI 連携（MCP）」を 1 つ足す（`renderer.js` で組み立てる。`index.html` は触らない）。見た目は既存の設定の部品をそのまま使い、新しい CSS は必要になったときだけ `src/ui-skin-common.css` に足す。

- 「AI 連携を有効にする」（既定オフ）と、状態の 1 行（待ち受け中は `127.0.0.1:47813` も出す）
- 「メモ・ラベル・お気に入りの変更を許可する」（既定オフ。段階 4 で足す）
- Claude Code 用の接続コマンド（1 行、トークンは伏せて表示）と「接続コマンドをコピー」
  - `claude mcp add --transport http worldshot-log http://127.0.0.1:47813/mcp --header "Authorization: Bearer <トークン>"`
- 「トークンを作り直す」（押すと古いトークンはすぐ無効になる）

| 場所 | 日本語 | English | 한국어 |
| --- | --- | --- | --- |
| 見出し | AI 連携（MCP） | AI integration (MCP) | AI 연동 (MCP) |
| 説明 | Claude などの AI クライアントから、写真とワールドの情報を検索できます。AI に渡した内容は、その AI サービスに送られます。 | Lets AI clients such as Claude search your photo and world information. Anything passed to the AI is sent to that AI service. | Claude 같은 AI 클라이언트에서 사진과 월드 정보를 검색할 수 있습니다. AI에 전달된 내용은 해당 AI 서비스로 전송됩니다. |
| 切り替え 1 | AI 連携を有効にする | Enable AI integration | AI 연동 사용 |
| 切り替え 2 | メモ・ラベル・お気に入りの変更を許可する | Allow changes to memos, labels, and favorites | 메모·라벨·즐겨찾기 변경 허용 |
| 状態 | 待ち受け中 | Listening | 대기 중 |
| 状態 | 停止中 | Stopped | 중지됨 |
| 状態 | ポートが使われているため開始できません | Could not start because the port is in use | 포트가 사용 중이어서 시작할 수 없습니다 |
| ボタン | 接続コマンドをコピー | Copy connection command | 연결 명령 복사 |
| ボタン | トークンを作り直す | Regenerate token | 토큰 다시 만들기 |
| 注記 | アプリを起動している間だけ使えます。写真の画像とファイルの場所は渡しません。 | Works only while the app is running. Photo images and file locations are not shared. | 앱이 실행 중일 때만 사용할 수 있습니다. 사진 이미지와 파일 위치는 전달하지 않습니다. |

- 韓国語の「ラベル」「お気に入り」は辞書にある既存の訳語に合わせる。英語の文にアポストロフィを入れない。

### 段階と完了条件

どの段階も、終わりに `npm.cmd run check` を通す。公開はしない。

| 段階 | 内容 | 完了条件 |
| --- | --- | --- |
| 1 | 新規 4 ファイルと `index.js` の配線。ツールは `get_library_summary` と `list_worlds`。有効化は `preferences.json` を手で書く（画面なし） | 単体テストと smoke（下）が通る。既定（オフ）ではポートが開かない。Claude Code から実際に 2 つのツールを呼べる |
| 2 | `search_photos` / `get_photo` / `get_world` | 単体テストが通る。数万枚のデータで 1 回の呼び出しが体感で待たされない（時間を測って記録する） |
| 3 | 設定の節、IPC、トークンの作り直し、文言の 3 言語 | 6 デザイン × 日英韓で文が切れない・はみ出さない。i18n の監査が通る。オン／オフで待ち受けがすぐ切り替わる |
| 4 | 書き込みのツール 3 つ、許可の切り替え、画面への反映 | 許可がオフだと `tools/list` に出ず、直接呼んでもエラーになる。変更が開いている一覧と写真詳細に反映される。新デザインでお気に入りの星が見える（色違いも） |
| 5 | Claude Desktop 対応（未決事項 1 の結論しだい） | 別途決める |

### テスト

- `scripts/test-mcp-protocol.js`（node --test）: 初期化、版の決め方、未知のメソッド、不正な JSON、通知に応答しないこと。
- `scripts/test-mcp-library-query.js`（node --test）: 期間・ワールド・お気に入り・ラベル・検索語の絞り込み、ページ送り、集計。行は手書きの配列で渡す。
- `scripts/test-mcp-http-server.js`（node --test）: 空きポートで起動し、トークンなし 401、`Origin` つき 403、`Host` 違い 403、1MB 超え、`GET` 405。
- `scripts/smoke-mcp-server.js`（electron）: テスト用のプロファイル（`WORLDSHOT_APPDATA_ROOT` など）で起動し、`fetch` で `initialize` → `tools/list` → `tools/call`。画面の起動完了ではなくポートの応答を待つ（画面が見えていない PC でも止まらないようにする）。
- 上の 3 つを `package.json` の `test:unit` に、smoke を `scripts/run-regression-checks.js` に足す。
- `check:security` は Electron 本体の版だけを見ているので、依存を足さないかぎり変更は要らない。

### 実装時に確かめること

- MCP の仕様の現行版で、対応する `protocolVersion` の一覧と、JSON 1 個で返す応答に必要なヘッダー。クライアントの求める版が一覧にあればそれを返し、無ければ自分の最新を返す。
- 上の `claude mcp add` の書き方が、今の Claude Code で通るか。
- 写真の検索の照合に使っている既存の関数（`scripts/test-photo-list-query.js` が対象にしているもの）をメインプロセスから使えるか。
- メモの長さの上限と、ラベルの正規化（`normalizePhotoLabelPayload`）。同じ制限をツールにも掛ける。
- `preferences.json` がバックアップ／復元の対象かどうか。対象なら、復元でトークンと有効・無効が書きかわらないようにする。
- 画面側で、ID を渡して一覧と写真詳細を取り直せる既存の処理。
- `src/index.js` には単一インスタンス制御（`requestSingleInstanceLock`）が見当たらない。足さない前提で設計している。

### 決定済み（2026-12-07、ユーザーが推奨どおりと回答）

以下は判断前の記録。3 つとも (a) に決まった: 初版は Claude Code だけ対応して Desktop は段階 5 で決める／書き込みは段階 4 で既定オフの別の許可として入れる／画像は渡さない。


1. Claude Desktop への対応方法。ローカルの HTTP を Claude Desktop から直接は指定できない見込み（設定ファイルは stdio の起動コマンド、画面から足すコネクターはクラウド経由）。選択肢: (a) 初版は Claude Code だけ対応し、Desktop は段階 5 で決める、(b) アプリの exe に中継だけの stdio モード（`--mcp-stdio`、DB は開かない）を足す、(c) 利用者に Node.js と `mcp-remote` を入れてもらう。推奨: (a)。(b) は標準入出力が通るかの検証が先に要る。
2. 書き込みを入れるか。選択肢: (a) 段階 4 で入れる（既定オフの別の許可）、(b) 読み取り専用のままにする。推奨: (a)。
3. 画像（サムネイル）を AI に渡すか。PRODUCT.md の「AI 処理のために画像を外部サーバーへ送らない」とぶつかる（AI クライアントに渡した画像は外部の AI サービスへ送られる）。選択肢: (a) 渡さない、(b) 既定オフの別の許可を付けて、1 枚ずつ縮小した画像を返すツールを足し、PRODUCT.md の文も直す。推奨: 初版は (a)。使い道がはっきりしてから (b) を検討する。
