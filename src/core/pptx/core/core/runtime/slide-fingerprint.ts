/**
 * @fileoverview Content fingerprint of a slide, used to decide whether the
 * save pipeline has to re-serialize it at all.
 *
 * ## Why a fingerprint rather than a dirty flag
 *
 * `PptxSlide.isDirty` was designed as an announcement: a mutation path sets it
 * and {@link processSlideForSave} skips everything else. Repo-wide it was set
 * in two places and never to `false`, so the guard was dead and every save
 * re-serialized every slide, flattening inheritance on slides the user never
 * touched.
 *
 * Announcing does not work here. There are >100 slide-mutation sites across
 * five bindings plus the SDK, the AI tool runner and the collaboration
 * reconciler, and every one of them would have to remember. One that forgot
 * would silently DISCARD the user's edit, which is far worse than a redundant
 * write. Worse still, the bindings hand `save()` fresh slide objects on every
 * call (immutable state updates), so nothing identity-based can work either.
 *
 * Observing the value works instead: hash the slide model at load, hash it
 * again at save, and re-serialize when the two differ. A mutation path cannot
 * forget to announce something it does not have to announce, and any field
 * added to `PptxSlide` in future is covered the moment it exists, in the safe
 * direction (unknown change -> looks dirty -> full re-serialization).
 *
 * ## Guarantees
 *
 * - Key order is irrelevant (`{a,b}` and `{b,a}` hash the same), because
 *   immutable spreads reorder keys freely. Each `key=value` entry is hashed
 *   from a fresh state and the entry digests are summed, so no key is sorted.
 * - An absent key and a key set to `undefined` hash the same, for the same
 *   reason.
 * - `isDirty`, `slideNumber` and `warnings` are excluded (see the note on slide-level keys below).
 * - Cycles terminate.
 * - Time is linear in the distinct objects reachable from the slide. Each object (array, typed
 *   array or record) is hashed from a fresh state and enters its parent as a 64-bit digest, so its
 *   contribution depends on its content alone, never on where else it appears. A synchronous
 *   fingerprint pass can reuse a subtree's digest across slides. A one-off fingerprint keeps
 *   digests for repeated references only.
 *
 * @module core/core/runtime/slide-fingerprint
 */
import type { PptxSlide } from '../../types';

/**
 * Above this length a string is sampled rather than hashed whole. Data URLs
 * for embedded video can be tens of megabytes and a full walk of every one of
 * them on every save would cost more than the re-serialization this exists to
 * avoid. The sample covers the head, the tail and a strided sweep of the
 * middle, so any real content swap (which changes bytes densely, or at least
 * changes the length) is caught.
 */
const FULL_HASH_LIMIT = 1 << 20;

/** Characters sampled from the middle of an over-long string. */
const SAMPLE_BUDGET = 1 << 15;

/**
 * Slide-level keys deliberately left out of the hash.
 *
 * - `isDirty` is the flag this whole mechanism replaces, not content.
 * - `slideNumber` is the slide's POSITION in the deck. Nothing in a
 *   `ppt/slides/slideN.xml` part depends on it (deck order lives in
 *   `p:sldIdLst`), and the save pipeline renumbers it itself on every save
 *   (`PptxPresentationSlidesReconciler`). Hashing it would mark every slide
 *   after a deleted or reordered one dirty, which is precisely the 99-slide
 *   rewrite this exists to prevent.
 *
 * - `warnings` are the load's compatibility notes about the slide. The save pipeline never reads
 *   them, and they are attached after the last slide has parsed, while a host may already hold
 *   (and edit) the slide without them (`PptxHandlerLoadOptions.editableSlides`).
 *
 * Nothing else may join this list without the same two-part argument: the
 * save pipeline must not read it, and something outside the user's control
 * must be changing it.
 */

/**
 * Streaming 64-bit string hash (two decorrelated 32-bit lanes, cyrb-style).
 * Not cryptographic: it only has to make an accidental collision between two
 * different slide states implausible.
 */
const SEED1 = 0xdeadbeef;
const SEED2 = 0x41c6ce57;

/**
 * `Math.imul`, read once. The hasher calls it for every character and byte,
 * and a global lookup is not free everywhere: inside a `node:vm` context, such
 * as the one Jest runs tests in, each `Math` read goes through the sandbox's
 * global object and costs far more than the multiply itself.
 */
const imul = Math.imul;

class SlideHasher {
	public h1 = SEED1;

	public h2 = SEED2;

	public updateChar(character: string): void {
		this.updateCode(character.charCodeAt(0));
	}

	/** Hashes one 32-bit value, such as a tag character's code or a length. */
	public updateCode(code: number): void {
		this.h1 = imul(this.h1 ^ code, 2654435761);
		this.h2 = imul(this.h2 ^ code, 1597334677);
	}

	public update(text: string, stride = 1): void {
		let h1 = this.h1;
		let h2 = this.h2;
		for (let index = 0; index < text.length; index += stride) {
			const code = text.charCodeAt(index);
			h1 = imul(h1 ^ code, 2654435761);
			h2 = imul(h2 ^ code, 1597334677);
		}
		this.h1 = h1;
		this.h2 = h2;
	}

	/** Hashes byte codes directly, without constructing a temporary string. */
	public updateBytes(bytes: Uint8Array, stride: number): void {
		let h1 = this.h1;
		let h2 = this.h2;
		for (let index = 0; index < bytes.length; index += stride) {
			const code = bytes[index] ?? 0;
			h1 = imul(h1 ^ code, 2654435761);
			h2 = imul(h2 ^ code, 1597334677);
		}
		this.h1 = h1;
		this.h2 = h2;
	}

	/** Folds a nested object's digest into this state. */
	public mix(d1: number, d2: number): void {
		// Multipliers other than `update`'s, so a digest never reads as a character.
		this.h1 = imul(this.h1 ^ d1, 0x85ebca6b);
		this.h2 = imul(this.h2 ^ d2, 0xc2b2ae35);
	}

	/** The two finalized 32-bit lanes of the current state. */
	public final1(): number {
		return (
			imul(this.h1 ^ (this.h1 >>> 16), 2246822507) ^ imul(this.h2 ^ (this.h2 >>> 13), 3266489909)
		);
	}

	public final2(): number {
		return (
			imul(this.h2 ^ (this.h2 >>> 16), 2246822507) ^ imul(this.h1 ^ (this.h1 >>> 13), 3266489909)
		);
	}

	public digest(): string {
		const h1 = this.final1();
		const h2 = this.final2();
		return `${(h2 >>> 0).toString(16).padStart(8, '0')}${(h1 >>> 0).toString(16).padStart(8, '0')}`;
	}
}

/** Scratch views reading a number's IEEE-754 bits, so hashing it builds no string. */
const NUMBER_BITS = new Float64Array(1);
const NUMBER_WORDS = new Uint32Array(NUMBER_BITS.buffer);

/** Tags separating the kinds of value, so a length never reads as a number. */
const TAG_STRING = 0x73;
const TAG_NUMBER = 0x64;
const TAG_ARRAY = 0x61;
const TAG_VIEW = 0x76;
const TAG_RECORD = 0x6f;

/**
 * The state after `key=`, from a fresh state, per record key. The same few
 * hundred keys recur on every node of the model, so each is hashed once. Keys
 * come from the document, so the cache stops growing at a bound.
 */
const KEY_STATES = new Map<string, readonly [number, number]>();
const KEY_STATE_LIMIT = 1 << 14;

function keyState(hasher: SlideHasher, key: string): void {
	const known = KEY_STATES.get(key);
	if (known) {
		hasher.h1 = known[0];
		hasher.h2 = known[1];
		return;
	}
	hasher.h1 = SEED1;
	hasher.h2 = SEED2;
	hasher.update(key);
	hasher.updateChar('=');
	if (KEY_STATES.size < KEY_STATE_LIMIT) {
		KEY_STATES.set(key, [hasher.h1, hasher.h2]);
	}
}

/** An object being hashed, one hashed once (digest not kept), or a kept digest. */
const ON_PATH = 1;
const SEEN_ONCE = 2;
type Visit = typeof ON_PATH | typeof SEEN_ONCE | { d1: number; d2: number };
const CYCLIC_FINGERPRINT = Symbol('cyclic slide fingerprint');

interface FingerprintTraversal {
	visits: Map<object, Visit>;
	/** Shared digests may be reused in another slide, so they must be independent of this path. */
	shared: boolean;
}

function hashString(hasher: SlideHasher, text: string): void {
	hasher.updateCode(TAG_STRING);
	hasher.updateCode(text.length);
	if (text.length <= FULL_HASH_LIMIT) {
		hasher.update(text);
		return;
	}
	const window = SAMPLE_BUDGET >> 2;
	hasher.update(text.slice(0, window));
	hasher.update(text.slice(text.length - window));
	const stride = Math.ceil(text.length / (SAMPLE_BUDGET >> 1));
	hasher.update(text, stride);
}

const CODE_UNDEFINED = 0x75; // 'u'
const CODE_NULL = 0x6e; // 'n'
const CODE_BOOL = 0x62; // 'b'
const CODE_ZERO = 0x30; // '0'
const CODE_ONE = 0x31; // '1'
const CODE_FUNC = 0x66; // 'f'
const CODE_SYMBOL = 0x79; // 'y'
const CODE_CYCLE = 0x63; // 'c'
const CODE_COMMA = 0x2c; // ','
const CODE_RBRACKET = 0x5d; // ']'

function hashValue(hasher: SlideHasher, value: unknown, traversal: FingerprintTraversal): void {
	if (value === undefined) {
		hasher.updateCode(CODE_UNDEFINED);
		return;
	}
	if (value === null) {
		hasher.updateCode(CODE_NULL);
		return;
	}
	switch (typeof value) {
		case 'string':
			hashString(hasher, value);
			return;
		case 'number':
			NUMBER_BITS[0] = value;
			hasher.updateCode(TAG_NUMBER);
			hasher.updateCode(NUMBER_WORDS[0]!);
			hasher.updateCode(NUMBER_WORDS[1]!);
			return;
		case 'boolean':
			hasher.updateCode(CODE_BOOL);
			hasher.updateCode(value ? CODE_ONE : CODE_ZERO);
			return;
		case 'bigint':
			hasher.update(`g${value}`);
			return;
		case 'function':
			// A callback on the model is not file content; its identity changes
			// on every render in every binding, so hashing it would make every
			// slide look dirty forever.
			hasher.updateCode(CODE_FUNC);
			return;
		case 'symbol':
			hasher.updateCode(CODE_SYMBOL);
			return;
		default:
			break;
	}

	const object = value as object;
	const { visits, shared } = traversal;
	const visit = visits.get(object);
	if (visit === ON_PATH) {
		if (shared) throw CYCLIC_FINGERPRINT;
		hasher.updateCode(CODE_CYCLE);
		return;
	}
	if (visit !== undefined && visit !== SEEN_ONCE) {
		hasher.mix(visit.d1, visit.d2);
		return;
	}
	visits.set(object, ON_PATH);
	const outer1 = hasher.h1;
	const outer2 = hasher.h2;
	hasher.h1 = SEED1;
	hasher.h2 = SEED2;
	hashContent(hasher, object, traversal, false);
	const d1 = hasher.final1();
	const d2 = hasher.final2();
	hasher.h1 = outer1;
	hasher.h2 = outer2;
	hasher.mix(d1, d2);
	visits.set(object, shared || visit === SEEN_ONCE ? { d1, d2 } : SEEN_ONCE);
}

function hashContent(
	hasher: SlideHasher,
	object: object,
	traversal: FingerprintTraversal,
	skipPositionKeys: boolean,
): void {
	if (Array.isArray(object)) {
		hasher.updateCode(TAG_ARRAY);
		hasher.updateCode(object.length);
		for (let i = 0; i < object.length; i++) {
			hashValue(hasher, object[i], traversal);
			hasher.updateCode(CODE_COMMA);
		}
		hasher.updateCode(CODE_RBRACKET);
	} else if (ArrayBuffer.isView(object)) {
		const bytes = new Uint8Array(
			(object as ArrayBufferView).buffer,
			(object as ArrayBufferView).byteOffset,
			(object as ArrayBufferView).byteLength,
		);
		hasher.updateCode(TAG_VIEW);
		hasher.updateCode(bytes.length);
		const stride = bytes.length > FULL_HASH_LIMIT ? Math.ceil(bytes.length / SAMPLE_BUDGET) : 1;
		hasher.updateBytes(bytes, stride);
	} else {
		const record = object as Record<string, unknown>;
		const outer1 = hasher.h1;
		const outer2 = hasher.h2;
		// The sum of the entry digests does not depend on key order.
		let sum1 = 0;
		let sum2 = 0;
		let entries = 0;
		for (const key in record) {
			if (!Object.prototype.hasOwnProperty.call(record, key)) continue;
			if (skipPositionKeys && (key === 'isDirty' || key === 'slideNumber' || key === 'warnings')) {
				continue;
			}
			const entry = record[key];
			// An absent key and an explicitly-undefined key are the same slide.
			if (entry === undefined) {
				continue;
			}
			keyState(hasher, key);
			hashValue(hasher, entry, traversal);
			sum1 = (sum1 + hasher.final1()) | 0;
			sum2 = (sum2 + hasher.final2()) | 0;
			entries++;
		}
		hasher.h1 = outer1;
		hasher.h2 = outer2;
		hasher.updateCode(TAG_RECORD);
		hasher.updateCode(entries);
		hasher.mix(sum1, sum2);
	}
}

/**
 * Stable content hash of everything the save pipeline can read off a slide.
 *
 * Two slides with the same fingerprint serialize to the same slide part; two
 * slides that differ anywhere at all, including in a field this module has
 * never heard of, get different fingerprints.
 */
export function fingerprintSlide(slide: PptxSlide): string {
	return fingerprintWithTraversal(slide, { visits: new Map(), shared: false });
}

function fingerprintWithTraversal(slide: PptxSlide, traversal: FingerprintTraversal): string {
	const hasher = new SlideHasher();
	const { visits } = traversal;
	try {
		visits.set(slide, ON_PATH);
		hashContent(hasher, slide, traversal, true);
		const d1 = hasher.final1();
		const d2 = hasher.final2();
		hasher.h1 = SEED1;
		hasher.h2 = SEED2;
		hasher.mix(d1, d2);
		visits.delete(slide);
	} catch (error) {
		visits.clear();
		// A digest containing a cycle marker depends on where the walk started.
		if (error === CYCLIC_FINGERPRINT) return fingerprintSlide(slide);
		// The walk is recursive, so pathologically deep attacker-supplied XML can
		// exhaust the stack, and a hostile getter on the model can throw. Either
		// way the answer is "cannot prove this slide is unchanged": return a value
		// nothing will ever match, so the slide is re-serialized in full.
		return `unhashable:${UNHASHABLE_COUNTER++}`;
	}
	return hasher.digest();
}

/** Makes every failed fingerprint distinct, so it can never match a baseline. */
let UNHASHABLE_COUNTER = 0;

/** Shares subtrees while visiting consecutive slides without yielding or mutating their models. */
export class SlideFingerprintPass {
	private readonly traversal: FingerprintTraversal = { visits: new Map(), shared: true };

	hash(slide: PptxSlide): string {
		// Limit retained digests across a large deck. The current slide still gets one complete walk.
		if (this.traversal.visits.size >= 1 << 16) this.clear();
		return fingerprintWithTraversal(slide, this.traversal);
	}

	clear(): void {
		this.traversal.visits.clear();
	}
}

/** Record `slides` as the state now sitting in the archive. */
export function recordSlideFingerprints(
	fingerprints: Map<string, string>,
	slides: readonly PptxSlide[],
): void {
	const pass = new SlideFingerprintPass();
	for (const slide of slides) {
		fingerprints.set(slide.id, pass.hash(slide));
	}
}

/**
 * True when this slide is byte-for-byte already in the archive.
 *
 * A slide with no recorded baseline (created this session, or arriving after a
 * `dispose()`) is never treated as unchanged: there is nothing in the archive
 * to fall back on, so it must be written.
 */
export function slideMatchesFingerprint(
	fingerprints: Map<string, string>,
	slide: PptxSlide,
	pass?: SlideFingerprintPass,
): boolean {
	const baseline = fingerprints.get(slide.id);
	return baseline !== undefined && baseline === (pass ? pass.hash(slide) : fingerprintSlide(slide));
}
