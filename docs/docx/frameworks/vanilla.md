# Vanilla JavaScript

Import the vanilla mount adapter and provide a host element. The returned handle includes load, save, update, destroy, and the custom element.

```ts
import { mountEditor } from 'docx-vanilla-viewer';

const editor = mountEditor(document.querySelector('#editor'), {
	documentModel: model,
	onDocumentChange(next) {
		model = next;
	},
});
```

`mountEditor` registers the `<docx-editor>` custom element the first time it runs. See the [complete binding contract](/bindings) or [try the vanilla demo](/demo-vanilla/).
