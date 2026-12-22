/**
 * The effects a slide show can play after an edit in the same session. The list a deck was loaded
 * with still names shapes that were deleted since, and paragraphs of text that became a graphic
 * (Convert to SmartArt); the save prunes the file the same way (`animation-raw-timing-prune`).
 */
import { hasTextProperties } from '../../core/types';
import type { PptxElement, PptxNativeAnimation } from '../../core/types';

type Start = Pick<PptxNativeAnimation, 'trigger' | 'triggerShapeId'>;

const isClick = ({ trigger }: Start): boolean =>
	trigger === 'onClick' || trigger === 'onShapeClick';

/** The effect as one on the whole object, without what only text has. */
function onWholeObject(animation: PptxNativeAnimation): PptxNativeAnimation {
	const { buildType: _build, textTarget: _text, iterate: _iterate, ...whole } = animation;
	if (whole.target?.type === 'shape') {
		const { backgroundOnly: _background, ...target } = whole.target;
		whole.target = target;
	}
	return whole;
}

/**
 * The loader starts everything in a bookmark's sequence at the bookmark. Without the bookmark each
 * effect starts as the file says: on a click, or with or after the one before.
 */
function withoutBookmark(animation: PptxNativeAnimation): PptxNativeAnimation {
	const {
		triggerBookmark: _bookmark,
		startConditions: _start,
		groupAutoStart: _auto,
		...rest
	} = animation;
	return { ...rest, trigger: animation.startMode ?? 'withPrevious' };
}

/** `animations` as they apply to `elements` (group children included), in playing order. */
export function animationsOnSlide(
	elements: readonly PptxElement[],
	animations: readonly PptxNativeAnimation[],
): PptxNativeAnimation[] {
	const present = new Map<string, PptxElement>();
	const visit = (element: PptxElement): void => {
		present.set(element.id, element);
		if (element.type === 'group') element.children.forEach(visit);
	};
	elements.forEach(visit);
	// A native id is one the loader never matched to an element, not a deleted element.
	const gone = (id: string | undefined): boolean =>
		id !== undefined && !/^\d+$/u.test(id) && !present.has(id);

	const kept: PptxNativeAnimation[] = [];
	const untriggered: PptxNativeAnimation[] = [];
	const whole = new Set<string>();
	const started = new Set<string>();
	/** The click of an effect that is left out: what played with it still waits for that click. */
	let click: Start | undefined;
	for (const loaded of animations) {
		const untriggeredNow = gone(loaded.triggerShapeId);
		const source =
			untriggeredNow && loaded.triggerBookmark !== undefined ? withoutBookmark(loaded) : loaded;
		let animation = source;
		const target = present.get(source.targetId ?? '');
		let dropped = gone(source.targetId);
		if (target && !hasTextProperties(target)) {
			const step =
				source.textTarget !== undefined ||
				(source.target?.type === 'shape' && source.target.backgroundOnly === true);
			if (step) {
				const key = [source.targetId, source.presetClass, source.groupId ?? '0'].join(':');
				dropped = whole.has(key);
				whole.add(key);
			}
			if (step || source.buildType) animation = onWholeObject(source);
		}
		if (click && (isClick(source) || click.triggerShapeId !== source.triggerShapeId)) {
			click = undefined;
		}
		if (dropped) {
			if (isClick(source)) click = source;
			continue;
		}
		if (click) {
			animation = { ...animation, trigger: click.trigger };
			click = undefined;
		}
		if (!untriggeredNow) {
			kept.push(animation);
			continue;
		}
		const { triggerShapeId } = animation;
		const rest = { ...animation };
		delete rest.triggerShapeId;
		delete rest.interactiveSequence;
		delete rest.interactiveRestart;
		const key = `${triggerShapeId}:${loaded.triggerBookmark ?? ''}`;
		if (!started.has(key) || isClick(rest)) rest.trigger = 'onClick';
		started.add(key);
		untriggered.push(rest);
	}
	return [...kept, ...untriggered];
}
