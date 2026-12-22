# Fields from other files

Word fields such as INCLUDETEXT and INCLUDEPICTURE show another file. A document names that file
freely: a local path, a network share or a web address. The editor never opens one. Update Field
(F9, or References > Update Fields) refreshes these fields only when the application sets
`fieldFileSource`:

```ts
editor.fieldFileSource = async ({ field, file }) => {
	// `file` was written by the document's author. Allow only names you know.
	const name = file.split(/[\\/]/).at(-1) ?? '';
	const url = library.get(name);
	return url ? new Uint8Array(await (await fetch(url)).arrayBuffer()) : undefined;
};
```

Return `undefined`, or throw, to leave the field as it is. A message then names the file. Opening,
printing and saving a document never call the function, except that "Update fields before printing"
is an update, and so is inserting a building block that holds such a field.

| Field          | What an update does                                                                                                                                                                                                                            |
| -------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| INCLUDETEXT    | Shows the body of the document (every format the editor opens), or the content of the bookmark the field names. The switches `\!` and `\c` are accepted and change nothing. Fields with the XML switches `\n`, `\t` or `\x` keep their result. |
| INCLUDEPICTURE | Shows the PNG, JPEG or GIF picture. It takes its own size, up to the text width; with `\* MERGEFORMAT`, or when the old picture is cropped, it fits the frame of the old one.                                                                  |

Included text keeps its direct formatting, its tables and the styles this document has under the
same id. It comes in without pictures and other objects, notes, comments, automatic list numbers,
bookmarks and content controls. Tracked changes count as accepted, and fields come in as the text
they show, so no field of the other file acts here. A message names what a reader would miss.

A field is left alone when it is locked, when its file name comes from a nested field, or when it
was saved without a result. One update asks for at most 64 files and 64 MB in total.

LINK, DDE, DDEAUTO and DATABASE keep their saved result. DDE starts another program and stays
refused.
