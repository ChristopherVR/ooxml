/**
 * Remembers the nodes and attributes of a tree that an edit is tried on. The result puts them back:
 * the elements stay the same ones, since what is noted about a page is kept by element.
 */
export function rememberTree(root: Element): () => void {
	const nodes = [root, ...Array.from(root.getElementsByTagName('*'))].map((node) => ({
		node,
		attributes: Array.from(node.attributes, ({ name, value }) => [name, value] as const),
		children: Array.from(node.childNodes),
	}));
	return () => {
		for (const { node, attributes, children } of nodes) {
			const had = new Set(attributes.map(([name]) => name));
			for (const { name } of Array.from(node.attributes))
				if (!had.has(name)) node.removeAttribute(name);
			for (const [name, value] of attributes)
				if (node.getAttribute(name) !== value) node.setAttribute(name, value);
			const now = Array.from(node.childNodes);
			if (now.length === children.length && now.every((child, at) => child === children[at]))
				continue;
			for (const child of now) node.removeChild(child);
			for (const child of children) node.appendChild(child);
		}
	};
}
