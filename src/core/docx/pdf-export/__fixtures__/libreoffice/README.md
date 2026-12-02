# LibreOffice Word PDF regression fixtures

These 12 unmodified DOCX files come from the LibreOffice core repository at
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

The one-page expectation for `tdf123243.docx` follows the LibreOffice test and #521.
Word 16 on the verification machine exported that control on two pages. Word 16
exported the other six pagination fixtures with the page counts asserted here.
