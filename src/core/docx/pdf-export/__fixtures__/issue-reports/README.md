# Word PDF export issue attachments

Each numbered directory contains the original reproducer and any DOCX controls
attached to the [corresponding GitHub issue](https://github.com/ChristopherVR/ooxml/issues?q=is%3Aissue+is%3Aclosed).
The same threads include reference PDFs saved from Word. The regression tests
check exported page breaks, text and picture positions, border geometry, and
list and watermark formatting. The tests use the redistributable font fixtures
or estimated metrics. Where a result depends on a system font, they check the
relevant relationship or supply the measurements needed for that case.
