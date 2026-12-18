// Plain-JavaScript half of the Svelte package (`openteams-svelte-viewer/runtime`): the raw store,
// the state and building-block helpers, plus what `Teams.svelte` imports. The build bundles the web
// component into it, and the published `Teams.svelte` imports from `./runtime.js` instead of
// `teams-viewer`.
export * from 'teams-viewer';
export * from 'teams-viewer/blocks';
// The shared kit's lifecycle and state helpers `Teams.svelte` runs on (bundled into this file).
export { createBindingController, followStore } from 'ooxml-ui/bindings';
export { readableState } from 'ooxml-ui/bindings/element-state';
export { teamsBlock, teamsBuildingBlocks, teamsState, teamsStore } from './store';
export {
	svelteTeamsOptions,
	type TeamsSvelteCallbacks,
	type TeamsSvelteExports,
	type TeamsSvelteProps,
} from './handlers';
