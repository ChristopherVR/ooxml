# JavaScript nativo

Importe el adaptador de montaje vanilla y proporcione un elemento anfitrión. El manejador devuelto incluye load, save, update, destroy y el elemento personalizado.

```ts
import { mountEditor } from 'docx-vanilla-viewer';

const editor = mountEditor(document.querySelector('#editor'), {
	documentModel: model,
	onDocumentChange(next) {
		model = next;
	},
});
```

`mountEditor` registra el elemento personalizado `<docx-editor>` la primera vez que se ejecuta. Consulte el [contrato completo de los adaptadores](/es/bindings) o [pruebe la demo de JavaScript nativo](/demo-vanilla/).
