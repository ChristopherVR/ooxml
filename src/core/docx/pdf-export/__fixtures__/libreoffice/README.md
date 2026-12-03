# LibreOffice Word PDF regression fixtures

The first 13 unmodified DOCX files come from the LibreOffice core repository at
[fb16f5bcf254144d72c2fe3e53d977cc498d4c30](https://github.com/LibreOffice/core/tree/fb16f5bcf254144d72c2fe3e53d977cc498d4c30/sw/qa).
They are distributed under the source repository's [MPL 2.0 license](https://github.com/LibreOffice/core/blob/fb16f5bcf254144d72c2fe3e53d977cc498d4c30/COPYING.MPL).
Paths below are relative to `sw/qa/`.

| Issues     | Source directory         | Files                                                                 |
| ---------- | ------------------------ | --------------------------------------------------------------------- |
| #521, #621 | `extras/ooxmlexport/data` | `tdf115719.docx`, `tdf115719b.docx`, `tdf123243.docx`                     |
| #622       | `extras/ooxmlexport/data` | `tdf137655.docx`                                                       |
| #623       | `core/layout/data`       | `floattable-deleted-anchor.docx`                                        |
| #623       | `core/text/data`         | `floattable-avoid-manip-ofst.docx`                                      |
| #624       | `extras/layout/data`     | `tdf170620.docx`                                                       |
| #625       | `extras/ooxmlexport/data` | `testWPGtextboxes.docx`, `WPGbodyPr.docx`, `fdo76591.docx`                |
| #625       | `extras/ooxmlimport/data` | `tdf48658_transparentOLEheader.docx`                                    |
| #626       | `extras/ooxmlexport/data` | `tdf95777.docx`                                                        |
| #699       | `extras/globalfilter/data` | `skipimages.docx`                                                    |

The one-page expectation for `tdf123243.docx` follows the LibreOffice test and #521.
Word 16 on the verification machine exported that control on two pages. Word 16
exported the other six pagination fixtures with the page counts asserted here.

[`tdf117982.docx`](https://github.com/LibreOffice/core/blob/8d2c7f9d472e7445b58f10df5fb1a365ebbb5573/sw/qa/extras/layout/data/tdf117982.docx)
comes from the revision pinned by the public Word corpus and is also under MPL 2.0. Word 16.0.20625
and LibreOffice 26.8.3.1 both place the right-hand text on the three fixed-height rows by omitting
automatic space above the first paragraph in those cells.

Word 16 (`Range.Information`) lays `skipimages.docx` out on two pages: the "PNG" caption ends page 1
and its picture paragraph starts page 2 (Word does not carry the keep-with-next caption over for a
floating picture), and "Textbox - normal text" sits below the 146 pt text box anchored in it.
