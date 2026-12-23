/**
 * Which media part a picture, sound, video or 3D model of the model may write.
 *
 * `imagePath`, `mediaPath` and `modelPath` name a part, and the model can come from a host or from
 * another person in a shared session. The one way to write such a part is {@link MediaParts.use}.
 */
import type JSZip from 'jszip';

import { partNameKey } from '../../../opc/part-names';
import {
	isRelationshipsItem,
	parseRelationships,
	relationshipSource,
	resolvePartPath,
} from '../../../opc/relationships';

/** Pictures, sounds, videos and models. Anything else keeps the part it has. */
const MEDIA_FILE =
	/\.(?:png|jpe?g|jfif|gif|bmp|dib|tiff?|svg|webp|avif|heic|ico|emf|wmf|emz|wmz|wdp|hdp|jxr|eps|pcx|pict|wav|mp3|m4a|m4b|aac|wma|aiff?|aifc|au|snd|midi?|rmi|ogg|oga|opus|flac|amr|mp4|m4v|mov|avi|wmv|asf|mpe?g|mpe|mpv|m2ts|mts|3gp|3g2|mkv|webm|ogv|glb|gltf)$/iu;
const MEDIA_FOLDER = /^ppt\/media\/[^/\\%?#:]+$/u;
const MEDIA_RELATIONSHIP = /\/(?:image|audio|video|media|model3d)$/iu;

interface Use {
	readonly source: string;
	readonly media: boolean;
}

const targetsOf = new WeakMap<object, { source: string; path: string; media: boolean }[]>();

/** The internal targets of a relationships part, kept for as long as the package holds that part. */
async function readTargets(part: JSZip.JSZipObject) {
	let targets = targetsOf.get(part);
	if (!targets) {
		const source = relationshipSource(part.name);
		targets = [];
		if (source !== undefined) {
			for (const { mode, target, type } of parseRelationships(await part.async('string')).values())
				if (mode !== 'External')
					targets.push({
						source,
						path: partNameKey(resolvePartPath(source, target)),
						media: MEDIA_RELATIONSHIP.test(type),
					});
		}
		targetsOf.set(part, targets);
	}
	return targets;
}

/** What an object of the model wants to write: its part and its bytes as a data URL. */
type Wish = readonly [path: unknown, data: unknown];

function* wishesOf(elements: readonly object[]): Generator<Wish> {
	for (const element of elements) {
		const value = element as Record<string, unknown>;
		yield [value.imagePath, value.imageData ?? value.posterImage];
		yield [value.modelPath, value.modelData];
		yield [value.mediaPath, value.mediaData];
		for (const list of [value.children, value.summaryTargets])
			if (Array.isArray(list)) yield* wishesOf(list as object[]);
	}
}

export class MediaParts {
	private zip: JSZip | undefined;
	/** The package as this save began: what the model adds during the save is no evidence. */
	private relationshipParts: JSZip.JSZipObject[] = [];
	private names = new Set<string>();
	private users: Map<string, Use[]> | undefined;
	/** Data that a part has already, by part. */
	private readonly same = new Map<string, Set<string>>();

	/** Take the package as it is before the elements of this save are written. */
	capture(zip: JSZip): void {
		this.zip = zip;
		this.names = new Set(Object.keys(zip.files).map(partNameKey));
		this.relationshipParts = Object.values(zip.files).filter(({ name }) =>
			isRelationshipsItem(name),
		);
		this.users = undefined;
	}

	/** Look up what {@link use} has to know about `elements`, before they are written. */
	async prepare(
		elements: readonly object[],
		source: string,
		toBytes: (data: string) => { bytes: Uint8Array } | null | undefined,
	): Promise<void> {
		for (const [path, data] of wishesOf(elements)) {
			if (typeof path !== 'string' || typeof data !== 'string') continue;
			const part = this.zip?.file(path);
			if (!part || this.same.get(path)?.has(data)) continue;
			this.users ??= await this.readUsers();
			if (!data.startsWith('data:') || this.mayWrite(path, source)) continue;
			const bytes = toBytes(data)?.bytes;
			const existing = bytes && (await part.async('uint8array'));
			if (
				existing?.length === bytes?.length &&
				existing?.every((byte, index) => byte === bytes![index])
			) {
				this.remember(path, data);
			}
		}
	}

	/**
	 * How `source` may use the part `path` for `data`: `write` it, `keep` it because it has these
	 * bytes, or `undefined` for a part of its own.
	 */
	use(path: string | undefined, source: string, data: string): 'write' | 'keep' | undefined {
		if (path === undefined) return undefined;
		if (this.same.get(path)?.has(data)) return 'keep';
		// Another object of this save has the part, with other bytes.
		if (this.same.has(path)) return undefined;
		if (!this.mayWrite(path, source)) return undefined;
		// The next object with this part and these bytes shares it.
		this.remember(path, data);
		return 'write';
	}

	/** Another object of this save shows `path` as it is: nothing may write other bytes there. */
	hold(path: string): void {
		if (!this.same.has(path)) this.same.set(path, new Set());
	}

	private remember(path: string, data: string): void {
		this.same.set(path, (this.same.get(path) ?? new Set()).add(data));
	}

	private mayWrite(path: string, source: string): boolean {
		if (!MEDIA_FILE.test(path)) return false;
		const key = partNameKey(path);
		if (!this.zip?.file(path)) {
			// A new part: only in the media folder, and not another spelling of one that is there.
			return (
				MEDIA_FOLDER.test(path) &&
				!Object.keys(this.zip?.files ?? {}).some((name) => partNameKey(name) === key)
			);
		}
		if (!this.names.has(key) || !this.users) return false;
		const users = this.users.get(key) ?? [];
		return (
			users.every((user) => user.source === source) &&
			(MEDIA_FOLDER.test(path) || users.some(({ media }) => media))
		);
	}

	private async readUsers(): Promise<Map<string, Use[]>> {
		const users = new Map<string, Use[]>();
		for (const part of this.relationshipParts) {
			for (const { path, source, media } of await readTargets(part)) {
				const list = users.get(path);
				if (list) list.push({ source, media });
				else users.set(path, [{ source, media }]);
			}
		}
		return users;
	}
}
