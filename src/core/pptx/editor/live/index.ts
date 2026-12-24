/** Showing a newer version of the open file as a change made by others. */
export {
	readVersion,
	VersionNotComparableError,
	type DeckState,
	type DeckVersion,
	type ReadDeck,
	type VersionInput,
} from './read-version';
export { identifySaved, identifyVersion, type IdentifiedDeck } from './deck-identity';
export {
	createVersionRewrite,
	type VersionRewrite,
	type VersionRewriteInput,
} from './version-rewrite';
export { createPartLookup } from './shared-parts';
