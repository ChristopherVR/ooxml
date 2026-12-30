// Format-neutral policy and document guidance. DOM-free and makes no request of its own.
export { documentGuidance } from './document-guidance';
export {
	AI_FEATURES,
	type AiConnection,
	type AiFeature,
	aiFeatureEnabled,
	type AiPolicy,
	type AiProviderSpec,
	aiWriteMode,
	type AiWriteMode,
	checkAiEndpoint,
	normalizeAiPolicy,
	userConnectionRefusal,
} from './policy';
