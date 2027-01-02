import { vi } from 'vitest';

/**
 * A room in which somebody else shared a slide on a layout that the file of the binding under test
 * lacks. The binding has to hand its `handler` to the room for the layout to come.
 */
export async function sharedLayoutRoom(
	Handler,
	{ configureViewerCollaborationMedia, writeSlidesToYDoc },
	Y,
) {
	const theirs = await Handler.create({
		initialSlideCount: 1,
		theme: { name: 'Theirs', colors: { accent1: '#123456' } },
	});
	const own = await Handler.create({ initialSlideCount: 1 });
	const addSharedLayout = vi.spyOn(own.handler, 'addSharedLayout');
	const docs = [new Y.Doc(), new Y.Doc()];
	for (const [from, to] of [docs, [...docs].reverse()]) {
		from.on('update', (update, origin) => {
			if (origin !== 'network') {
				Y.applyUpdate(to, update, 'network');
			}
		});
	}
	const [doc, theirDoc] = docs;
	const release = configureViewerCollaborationMedia(
		theirDoc,
		() => undefined,
		null,
		() => theirs.handler,
	);
	const [layout] = theirs.data.slideMasters[0].layouts;
	const [blank] = (
		await theirs.handler.load(await theirs.handler.save([theirs.createSlide(layout.name).build()]))
	).slides;
	writeSlidesToYDoc([blank], theirDoc, {
		createMap: () => new Y.Map(),
		createArray: () => new Y.Array(),
		createText: () => new Y.Text(),
	});
	return {
		doc,
		handler: own.handler,
		addSharedLayout,
		/** The name of the layout in the file of the binding under test, once it is there. */
		arrived: () =>
			vi.waitFor(
				async () => {
					const part = await addSharedLayout.mock.results[0]?.value;
					if (!part) {
						throw new Error('The layout has not come.');
					}
					return part;
				},
				{ timeout: 10_000, interval: 50 },
			),
		dispose() {
			release();
			docs.forEach((one) => one.destroy());
			theirs.handler.dispose();
			own.handler.dispose();
		},
	};
}
