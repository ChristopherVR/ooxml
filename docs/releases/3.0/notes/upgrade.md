## Breaking

- `ooxml-core/pptx` and PowerPoint viewers: `PptxSlide.id` of an added slide no longer becomes a part path after `save()`. It stays the same while the deck is open; do not read a path from it.
- `ooxml-ui`, Word viewers, Excel viewers, PowerPoint viewers and Visio viewers: after File > New the first save arrives as Save As, without the identity of the file that was open before. An app that stores the files has to store it as a new file.

## Migration

- All packages: update the OOXML packages you use together. Packages that depend on `ooxml-core` or `ooxml-ui` ask for 3.0 from their next release.
- `ooxml-ui`, Word viewers, Excel viewers, PowerPoint viewers and Visio viewers: everyone in a shared room should use the same version, since older ones cannot combine some of the new edits.
