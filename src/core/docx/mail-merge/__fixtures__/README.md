# Word IF table fixtures

These DOCX files are the original reproducer and two-paragraph control attached to issue #675.
The accompanying Word 16 reference PDFs are available on the issue. Word updated the fields
without a data source, so it shows the merge placeholder instead of the value used by the tests.

- [Issue #675 and its attachments](https://github.com/ChristopherVR/ooxml/issues/675#issuecomment-7358487559)

`if-no-operator.docx` and `if-no-operator-mergefield.docx` are the reproducers attached to issue
#689: `IF expression "yes" "no"` without a relational operator, with a literal and with a
MERGEFIELD as the expression. Word 16's Fields.Update gives "A: yes" and "B: no" for the first.

- [Issue #689](https://github.com/ChristopherVR/ooxml/issues/689)

`if-table-labels-in-code.docx` is the reproducer attached to issue #688: the labels in the tables
of the IF branches are typed in the field code (`w:instrText`), which Word shows in the result.

- [Issue #688](https://github.com/ChristopherVR/ooxml/issues/688)
