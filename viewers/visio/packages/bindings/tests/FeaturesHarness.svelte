<script lang="ts">
  import { untrack } from 'svelte';
  import { setOfficeDefaults } from '../src/svelte-features';
  import FeaturesPage from './FeaturesPage.svelte';
  import type { PageConfig } from './feature-pages';
  let { initial }: { initial: PageConfig } = $props();
  let config = $state.raw<PageConfig>(untrack(() => initial));
  // Without `defaults` at mount there is no provider at all.
  if (untrack(() => initial).defaults) setOfficeDefaults(() => config.defaults ?? {});
  let page: ReturnType<typeof FeaturesPage>;
  export function update(next: PageConfig) { config = next; }
  export function hooks() { return page.hooks(); }
</script>
<FeaturesPage bind:this={page} {config} />
