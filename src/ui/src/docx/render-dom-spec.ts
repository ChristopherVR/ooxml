import { DOMSerializer, type Attrs, type DOMOutputSpec } from 'prosemirror-model';

/** `DOMSerializer.renderSpec` with its last parameter, which the published types leave out. */
type RenderSpec = (
	document: Document,
	spec: DOMOutputSpec,
	xmlNS: string | null,
	attrs: Attrs,
) => { dom: Node; contentDOM?: HTMLElement };

/**
 * What a node's or mark's DOM spec draws, for a view that does it itself. ProseMirror is given
 * the attributes, as its own serializer does, so that it refuses an array among them as an element.
 */
export function renderDomSpec(
	{ attrs }: { readonly attrs: Attrs },
	spec: DOMOutputSpec,
	owner: Document = document,
): { dom: HTMLElement; contentDOM?: HTMLElement } {
	const render: RenderSpec = DOMSerializer.renderSpec;
	return render(owner, spec, null, attrs) as { dom: HTMLElement; contentDOM?: HTMLElement };
}
