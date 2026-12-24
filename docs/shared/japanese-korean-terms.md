# Japanese and Korean terms

How the Japanese and Korean interface strings were checked, which terms come from a page Microsoft
publishes, which do not, and how to correct one.

**No native speaker of either language has read these strings.** What was done on 2026-12-24 is a
reading of every string and a comparison of the terms with public sources. That finds a wrong
term, two names for one thing, a lost placeholder or an English word order in an address. It does not
replace a native reader's ear for tone.

## What was checked

About 14,150 strings in each language (some 9,400 different ones): Word, Excel, PowerPoint, Visio,
Teams, the options, picture, chart, SmartArt, equation, add-in, macro and Share strings they have
in common, and the Office suite's own. The OneDrive messages of the suite are not part of it.

1. The strings were listed from the sources with their English text and read in full, for meaning,
   register (noun forms on buttons, です/ます and 합니다/하세요 in sentences), spacing, particles after a
   placeholder (을(를) and similar), long vowels in katakana, width of punctuation, placeholders and
   agreement between the products.
2. 178 Japanese and 177 Korean articles of support.microsoft.com, most of them the same article,
   and the Office enumeration pages of learn.microsoft.com were fetched and used as a word list.
   About 4,860 of the Japanese and 4,780 of the Korean strings occur there word for word. For a
   short word that says only that Microsoft uses it, not that the page describes the same command.
3. Terms with a page that names the same thing went into the table
   [`japanese-korean-terms.json`](https://github.com/ChristopherVR/ooxml/blob/main/scripts/checks/japanese-korean-terms.json),
   with the page. `japanese-korean-terms.test.mjs` beside it fails when a dictionary says something
   else, and also holds the spelling of words that had two forms.

Two limits of the sources matter. Many support pages are translated by machine, so where a page
disagrees with itself, the term it uses as a command name was taken. The Korean enumeration pages
on learn.microsoft.com are not translated at all, so they prove nothing about Korean.

## Sources

| What                                           | Page (`ja-jp` and `ko-kr`)                                                                                                                                                                                                                                                       |
| ---------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| SmartArt layout names                          | [All SmartArt graphics described](https://support.microsoft.com/ja-jp/office/graphics-visuals/all-smartart-graphics-described)                                                                                                                                                   |
| SmartArt categories                            | [Choose a SmartArt graphic](https://support.microsoft.com/ja-jp/office/graphics-visuals/choose-a-smartart-graphic)                                                                                                                                                               |
| Animation effects                              | [Effects in PowerPoint for the web](https://support.microsoft.com/ja-jp/powerpoint/animation-effects-available-in-powerpoint-for-the-web), [MsoAnimEffect](https://learn.microsoft.com/ja-jp/office/vba/api/powerpoint.msoanimeffect) (Japanese only)                            |
| Bevels, materials, 3-D cameras (Japanese only) | [MsoBevelType](https://learn.microsoft.com/ja-jp/office/vba/api/office.msobeveltype), [MsoPresetMaterial](https://learn.microsoft.com/ja-jp/office/vba/api/office.msopresetmaterial), [MsoPresetCamera](https://learn.microsoft.com/ja-jp/office/vba/api/office.msopresetcamera) |
| Word's built-in styles (Japanese only)         | [WdBuiltinStyle](https://learn.microsoft.com/ja-jp/office/vba/api/word.wdbuiltinstyle)                                                                                                                                                                                           |
| PivotTable labels                              | [Pivot data in a PivotTable](https://support.microsoft.com/ja-jp/excel/pivot-data-in-a-pivottable-or-pivotchart), [Calculate values in a PivotTable](https://support.microsoft.com/ja-jp/excel/calculate-values-in-a-pivottable)                                                 |
| Meeting organizer in Korean (이끌이)           | [Roles in a Teams meeting](https://support.microsoft.com/ko-kr/office/microsoft-teams-%EB%AA%A8%EC%9E%84%EC%9D%98-%EC%97%AD%ED%95%A0-c16fa7d0-1666-4dde-8686-0a0bfe16e019)                                                                                                       |

The other 90 or so interface terms each have their page in the JSON table.

## Glossary

The main terms; the table has all of them.

| English                | Japanese                      | Korean                |
| ---------------------- | ----------------------------- | --------------------- |
| Row Labels             | 行ラベル                      | 행 레이블             |
| Column Labels          | 列ラベル                      | 열 레이블             |
| Grand Total            | 総計                          | 총합계                |
| Workbook               | ブック                        | 통합 문서             |
| Conditional Formatting | 条件付き書式                  | 조건부 서식           |
| Data Validation        | データの入力規則              | 데이터 유효성 검사    |
| Name Manager           | 名前の管理                    | 이름 관리자           |
| Goal Seek              | ゴール シーク                 | 목표값 찾기           |
| Trendline              | 近似曲線                      | 추세선                |
| Error Bars             | 誤差範囲                      | 오차 막대             |
| Legend                 | 凡例                          | 범례                  |
| Header, Footer         | ヘッダー、フッター            | 머리글, 바닥글        |
| Entrance, Exit         | 開始、終了                    | 나타내기, 끝내기      |
| Animation Pane         | アニメーション ウィンドウ     | 애니메이션 창         |
| Handouts               | 配布資料                      | 유인물                |
| Custom Show            | 目的別スライド ショー         | 재구성한 쇼           |
| Bevel                  | 面取り                        | 입체 효과             |
| Glow                   | 光彩                          | 네온                  |
| Quick Access Toolbar   | クイック アクセス ツール バー | 빠른 실행 도구 모음   |
| Customize the Ribbon   | リボンのユーザー設定          | 리본 메뉴 사용자 지정 |
| Add-ins                | アドイン                      | 추가 기능             |
| Comments               | コメント                      | 메모                  |

Some words depend on the product, and that is right: gridlines are 枠線 in Excel and グリッド線 in
Word; a caption is 図表番号 in Word and キャプション in a photo album; a funnel is じょうご as a chart and
フィルター as a SmartArt layout; notes are メモ in Excel and ノート in PowerPoint.

Where Microsoft itself uses two words, one is used here: 장치 (not 디바이스), 복사본 (not 사본), 로드
(not 불러오기), 응용 프로그램 (not 애플리케이션), 최소값 and 최대값 (the pages' usual spelling; the
standard-language dictionary writes 최솟값 and 최댓값), 리본 메뉴 (not 리본).

## Terms without a public source

The JSON table lists them under `chosen`. The groups, and why the wording was chosen:

- **Korean bevels, materials and 3-D cameras.** The Korean pages are in English. The names are the
  ones the PowerPoint gallery strings already had, now the same in every product.
- **Korean animation names** beyond the ones on the PowerPoint for the web page: descriptive names.
  That page calls Fade 페이드인 and 페이드; 밝기 변화 is kept, the name Korean articles on desktop
  PowerPoint give it, but no page of Microsoft's was found that confirms it.
- **Transitions.** The Japanese PpEntryEffect page mixes old names and machine translation
  ("黒を左に表示"), so it was not followed where it is plainly not a name.
- **Picture layouts of SmartArt and the newer layouts** (text cards, Meet the Team,
  numbered dots). The page translates the picture layouts by machine, as in
  "画像ブロックを曲げる" and "번갈아 가며 그림 블록", or does not list the layout.
- **Korean SmartArt names without 형.** The page writes both 기본 주기 and 무지향 주기형; ours
  follow the form with 형, except names that end in 목록 and a few layouts the page does not name so.
- **3-D camera names in Japanese** use the enumeration's words in the gallery's form,
  such as 不等角投影 1: 左 for 等角投影 (不等角投影 1、左).
- **Shape names.** The MsoAutoShapeType page is machine translated (Can is "できること"), so it
  was not used.
- **Word styles.** The page has タイトル for Title; 表題 is kept as the name
  we know from the Japanese Word, without a page to show for it.
  No page was found for the Korean style names.
- **PivotTable's (All), (blank) and Sum of.** No page shows (すべて), (空白), 合計 / 売上 or 합계 : 매출 as
  captions. A workbook that holds other captions is read as it is.
- **Mail merge.** No page was found with the Japanese or Korean templates of Word. Ours follow the
  usual order: the family name first, 様 or 님 after the name, the address from the largest part to
  the smallest, the Japanese postal code first and the Korean one last.
- **Equation, macro and co-authoring messages** are ours, so they have no counterpart to compare.

## Suggesting a correction

A correction from a native speaker or a user of the Japanese or Korean Office is worth more than
any of the above.

1. Open a [bug report](https://github.com/ChristopherVR/ooxml/issues/new?template=bug_report.yml)
   with the text you saw, where it is, and what it should say. A screenshot of the same command in
   Office or a link to a Microsoft page settles most questions, but is not required.
2. Or change it: the strings are in `src/core/i18n`, `src/core/diagram/strings`,
   `src/core/xlsx/ui`, `src/ui/src/<product>` and `viewers/pptx/packages/locales/src/{ja,ko}`. Keep
   every `{placeholder}` and look for the same term in the other products.
3. Run `node --test scripts/checks/japanese-korean-terms.test.mjs`. If it fails because the table
   has the old term, change the table too. With a page, put the term under `published`; without
   one, under `chosen`, and say above why.
