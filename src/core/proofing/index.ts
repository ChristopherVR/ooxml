/**
 * `ooxml-core/proofing`: checks spelling and grammar while people type, with the services a host
 * supplies (`ProofingProviders` of `ooxml-core/embedding`).
 *
 * DOM-free and format-neutral. There is no dictionary and no grammar engine here, and nothing goes
 * anywhere but to those services. An editor reads its paragraphs into `ProofingParagraph`s, calls
 * `update()` as they change and draws `marks()`.
 */
export {
	createProofingChecker,
	type ProofingChecker,
	type ProofingCheckerOptions,
	type ProofingMark,
} from './checker';
export type { ProofingParagraph, ProofingStretch } from './paragraph';
