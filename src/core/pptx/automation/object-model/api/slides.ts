/** Slides, slide layouts and slide masters. */
import type { PptxSlide, PptxSlideLayout, PptxSlideMaster } from '../../../index';
import { shownLayoutPath } from '../../../core/utils/room-layout-name';
import { applyLayoutToSlide } from '../../tools/layout-tools';
import { addSlide, deleteSlides, reorderSlides } from '../../tools/slide-tools';
import { PowerPointApiError, invalid, notFound, unsupported } from '../errors';
import { exportSlide } from '../model/export-slide';
import { slideNumberOf } from '../model/insert-slides';
import { shapesOf, type ShapeOwner } from '../model/shapes';
import type { DataOwner } from '../runtime/attached-data';
import { ClientObject } from '../runtime/client-object';
import { argumentModel, queueCall, queueResult } from '../runtime/calls';
import type { ClientResult } from '../runtime/client-result';
import type { NavigationMember, ObjectMembers } from '../runtime/object-types';
import { ClientCollection } from '../runtime/collection';
import type { DeckTransaction } from '../runtime/deck-transaction';
import { indexValue, numberValue } from '../runtime/values';
import { CustomXmlPartCollection, TagCollection } from './attached';
import { HyperlinkCollection } from './hyperlinks';
import { ShapeCollection } from './shapes';

interface LayoutModel {
	layout: PptxSlideLayout;
	master: PptxSlideMaster;
}

/** The shapes of an owner, each with an id of its own. */
async function shapesIn(owner: ShapeOwner, transaction: DeckTransaction): Promise<ShapeOwner> {
	await transaction.prepareShapes(owner.data, shapesOf(owner));
	return owner;
}

/** The custom XML of a layout or a master, by its part. */
const partXml = <M>(partOf: (model: M) => string): NavigationMember<M> => ({
	type: () => CustomXmlPartCollection,
	get: (model): { owner: DataOwner } => ({ owner: { kind: 'part', key: partOf(model) } }),
});

export class SlideLayout extends ClientObject {
	declare readonly id: string;
	declare readonly name: string;
	declare readonly shapes: ShapeCollection;
	declare readonly customXmlParts: CustomXmlPartCollection;

	static readonly members: ObjectMembers<LayoutModel> = {
		properties: {
			id: { get: ({ layout }) => layout.path },
			name: { get: ({ layout }) => layout.name ?? '' },
		},
		navigation: {
			shapes: {
				type: () => ShapeCollection,
				get: ({ layout }, transaction) =>
					shapesIn({ data: { kind: 'part', key: layout.path }, layout }, transaction),
			},
			customXmlParts: partXml(({ layout }) => layout.path),
		},
	};
}

const findLayout = (master: PptxSlideMaster, path: unknown): LayoutModel | undefined => {
	const layout = master.layouts?.find((candidate) => candidate.path === path);
	return layout && { layout, master };
};

export class SlideLayoutCollection extends ClientCollection<SlideLayout> {
	static readonly members: ObjectMembers<PptxSlideMaster> = {
		properties: {},
		collection: {
			type: () => SlideLayout,
			keys: (master) => (master.layouts ?? []).map(({ path }) => path),
			find: findLayout,
		},
	};
}

export class SlideMaster extends ClientObject {
	declare readonly id: string;
	declare readonly name: string;
	declare readonly layouts: SlideLayoutCollection;
	declare readonly shapes: ShapeCollection;
	declare readonly customXmlParts: CustomXmlPartCollection;

	static readonly members: ObjectMembers<PptxSlideMaster> = {
		properties: {
			id: { get: (master) => master.path },
			name: { get: (master) => master.name ?? '' },
		},
		navigation: {
			layouts: { type: () => SlideLayoutCollection, get: (master) => master },
			shapes: {
				type: () => ShapeCollection,
				get: (master, transaction) =>
					shapesIn({ data: { kind: 'part', key: master.path }, master }, transaction),
			},
			customXmlParts: partXml((master) => master.path),
		},
	};
}

const mastersOf = async (transaction: DeckTransaction) =>
	(await transaction.deck()).slideMasters ?? [];

export class SlideMasterCollection extends ClientCollection<SlideMaster> {
	static readonly members: ObjectMembers<DeckTransaction> = {
		properties: {},
		collection: {
			type: () => SlideMaster,
			keys: async (transaction) => (await mastersOf(transaction)).map(({ path }) => path),
			find: async (transaction, key) =>
				(await mastersOf(transaction)).find(({ path }) => path === key),
		},
	};
}

/** The layout of a slide, with its master. */
async function layoutOf(slide: PptxSlide, transaction: DeckTransaction): Promise<LayoutModel> {
	for (const master of await mastersOf(transaction)) {
		const found = findLayout(master, shownLayoutPath(slide.layoutPath));
		if (found) return found;
	}
	throw notFound('The slide has no layout in this presentation');
}

const slideOwner = async (slide: PptxSlide, transaction: DeckTransaction): Promise<DataOwner> => ({
	kind: 'slide',
	key: await transaction.slideKey(slide),
});

/** Applies the layout; each placeholder it adds gets an id no shape of the slide had before. */
async function addPlaceholders(
	slide: PptxSlide,
	layout: PptxSlideLayout,
	transaction: DeckTransaction,
): Promise<void> {
	const owner: ShapeOwner = { data: await slideOwner(slide, transaction), slide };
	const before = new Set(shapesOf(owner));
	applyLayoutToSlide(await transaction.deck(), slide, layout);
	for (const element of shapesOf(owner))
		if (!before.has(element))
			element.shapeId = String(await transaction.newShapeId(owner.data, shapesOf(owner)));
}

export class Slide extends ClientObject {
	declare readonly id: string;
	/** Zero-based position in the presentation. */
	declare readonly index: number;
	declare readonly layout: SlideLayout;
	declare readonly slideMaster: SlideMaster;
	declare readonly shapes: ShapeCollection;
	declare readonly hyperlinks: HyperlinkCollection;
	declare readonly tags: TagCollection;
	declare readonly customXmlParts: CustomXmlPartCollection;

	static readonly members: ObjectMembers<PptxSlide> = {
		properties: {
			index: {
				get: async (slide, transaction) => (await transaction.deck()).slides.indexOf(slide),
			},
			// Last, since the id of a new slide comes from saving it.
			id: { get: (slide, transaction) => transaction.slideId(slide) },
		},
		navigation: {
			layout: { type: () => SlideLayout, get: layoutOf },
			slideMaster: {
				type: () => SlideMaster,
				get: async (slide, transaction) => (await layoutOf(slide, transaction)).master,
			},
			shapes: {
				type: () => ShapeCollection,
				get: async (slide, transaction) =>
					shapesIn({ data: await slideOwner(slide, transaction), slide }, transaction),
			},
			hyperlinks: {
				type: () => HyperlinkCollection,
				get: async (slide, transaction) =>
					shapesIn({ data: await slideOwner(slide, transaction), slide }, transaction),
			},
			tags: { type: () => TagCollection, get: slideOwner },
			customXmlParts: {
				type: () => CustomXmlPartCollection,
				get: async (slide, transaction) => ({ owner: await slideOwner(slide, transaction) }),
			},
		},
	};

	/** Gives the slide another layout of the presentation. */
	applyLayout(slideLayout: SlideLayout): void {
		queueCall<PptxSlide>(this, 'applyLayout', [slideLayout], async (slide, args, transaction) => {
			const { layout } = await argumentModel<LayoutModel>(args[0], SlideLayout, transaction);
			const data = await slideOwner(slide, transaction);
			await transaction.prepareShapes(data, shapesOf({ data, slide }));
			await addPlaceholders(slide, layout, transaction);
		});
	}

	/** A presentation with this slide alone, as Base64. Changes queued before are in it. */
	exportAsBase64(): ClientResult<string> {
		return queueResult<PptxSlide, string>(this, 'exportAsBase64', [], (slide, _args, transaction) =>
			exportSlide(slide, transaction),
		);
	}

	/** Removes the slide. Nothing happens when it is gone already; the last one has to stay. */
	delete(): void {
		queueCall<PptxSlide>(
			this,
			'delete',
			[],
			async (slide, _args, transaction) => {
				const pptxData = await transaction.deck();
				deleteSlides({ pptxData }, { slideIndexes: [pptxData.slides.indexOf(slide)] });
			},
			{ optional: true },
		);
	}

	moveTo(slideIndex: number): void {
		queueCall<PptxSlide>(this, 'moveTo', [slideIndex], async (slide, args, transaction) => {
			const pptxData = await transaction.deck();
			const newOrder = pptxData.slides.map((_slide, index) => index);
			const to = indexValue(args[0], newOrder.length, 'slide index');
			newOrder.splice(to, 0, ...newOrder.splice(pptxData.slides.indexOf(slide), 1));
			reorderSlides({ pptxData }, { newOrder });
		});
	}
}

export interface AddSlideOptions {
	/** The position of the new slide. The end when left out or outside the presentation. */
	index?: number;
	/** A layout of the slide master. Its first one when only the master is given. */
	layoutId?: string;
	/** The master of the slide before when left out. */
	slideMasterId?: string;
}

/** The layout a new slide gets. */
function layoutFor(
	masters: readonly PptxSlideMaster[],
	previous: PptxSlide | undefined,
	{ layoutId, slideMasterId }: AddSlideOptions,
): PptxSlideLayout {
	const before = shownLayoutPath(previous?.layoutPath);
	const master =
		slideMasterId === undefined
			? (masters.find((candidate) => findLayout(candidate, before)) ?? masters[0])
			: masters.find(({ path }) => path === slideMasterId);
	if (!master) throw notFound('The presentation has no such slide master');
	const layout =
		layoutId === undefined
			? ((slideMasterId === undefined ? findLayout(master, before)?.layout : undefined) ??
				master.layouts?.[0])
			: findLayout(master, layoutId)?.layout;
	if (!layout) throw notFound('The slide master has no such layout');
	return layout;
}

export class SlideCollection extends ClientCollection<Slide> {
	static readonly members: ObjectMembers<DeckTransaction> = {
		properties: {},
		collection: {
			type: () => Slide,
			keys: async (transaction) =>
				Promise.all((await transaction.deck()).slides.map((slide) => transaction.slideKey(slide))),
			find: (transaction, key) => transaction.slideByKey(String(key)),
			keyOf: (id, transaction) =>
				/^\d{1,10}(?:#\d*)?$/u.test(id) ? transaction.slideKeyOfId(slideNumberOf(id)) : undefined,
			missing: (id) =>
				new PowerPointApiError('SlideNotFound', `There is no slide "${id.slice(0, 100)}"`),
		},
	};

	/** Adds a slide with the empty placeholders of its layout. */
	add(options?: AddSlideOptions): void {
		queueCall<DeckTransaction>(this, 'add', [options], async (transaction, args) => {
			const wanted = (args[0] ?? {}) as AddSlideOptions;
			if (typeof wanted !== 'object') throw invalid('Expected an options object');
			for (const name of Object.keys(wanted))
				if (!['index', 'layoutId', 'slideMasterId'].includes(name))
					throw unsupported(`The option "${name}" is not supported`);
			const pptxData = await transaction.deck();
			const { slides } = pptxData;
			const at = numberValue(wanted.index ?? slides.length, -Infinity, Infinity);
			// A position outside the presentation stands for its end.
			const index = Number.isInteger(at) && at >= 0 && at < slides.length ? at : slides.length;
			const layout = layoutFor(pptxData.slideMasters ?? [], slides[index - 1], wanted);
			addSlide({ pptxData }, { insertAfterIndex: index - 1 });
			// `insertAfterIndex` has no value for the start, so the new slide is moved there.
			if (index === 0) slides.unshift(...slides.splice(-1));
			slides.forEach((slide, position) => {
				slide.slideNumber = position + 1;
			});
			const added = slides[index];
			if (added) await addPlaceholders(added, layout, transaction);
		});
	}
}
