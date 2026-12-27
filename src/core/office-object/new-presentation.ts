import { PresentationBuilder } from 'ooxml-core/pptx';

export async function newPresentation(): Promise<Uint8Array> {
	const { handler, data } = await PresentationBuilder.create({ initialSlideCount: 1 });
	try {
		return new Uint8Array(await handler.save(data.slides));
	} finally {
		handler.dispose?.();
	}
}
