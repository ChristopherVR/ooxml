<script lang="ts">
  import type { CloudOpenedFile } from 'ooxml-core/embedding';
  import { deferredHandle, mountEditor, svelteEditorOptions, type EditorBinding, type EditorEventHandlers, type EditorHandle, type EditorOptions, type EditorProps } from './index';
  type Props = EditorProps & {
    ondocumentchange?: EditorEventHandlers['document-change'];
    ondocumenterror?: EditorEventHandlers['document-error'];
    ondocumentwarning?: EditorEventHandlers['document-warning'];
    onpagechange?: EditorEventHandlers['page-change'];
    ondirtychange?: EditorEventHandlers['dirty-change'];
    onfilecommand?: EditorEventHandlers['file-command'];
    onreadonlychange?: EditorEventHandlers['readonly-change'];
    onribbonaction?: EditorEventHandlers['ribbon-action'];
    onribboncustomize?: EditorEventHandlers['ribbon-customize'];
    onribbonaddin?: EditorEventHandlers['office-ribbon-add-in'];
    oncollaborationchange?: EditorEventHandlers['collaboration-change'];
    onfieldselect?: EditorEventHandlers['field-select'];
    onselectionchange?: EditorEventHandlers['selection-change'];
  };
  let { documentModel, fileName, reviewAuthor, reviewDisplay, themeColors, readOnly = false, locale = 'en', theme = 'auto', showThumbnails = false, atomicFields = false, highlightEditableControls = false, contentLockAllowsFormatting = false, fieldShading = 'never', decorations = [], readAloud, showToolbar = true, hiddenActions = [], ribbonAddIns, collaboration, customization, storage, fileProviders, onlineVideoHosts, onlineVideoSearch, buildingBlocksStore, documentSigner, fonts, limits, ondocumentchange, ondocumenterror, ondocumentwarning, onpagechange, ondirtychange, onfilecommand, onreadonlychange, onribbonaction, onribboncustomize, onribbonaddin, oncollaborationchange, onfieldselect, onselectionchange }: Props = $props();
  let binding: EditorBinding | undefined;
  const handle = deferredHandle(() => binding);
  // Live `element` and `dirty`, the same handle vocabulary as the other frameworks (`EDITOR_HANDLE_KEYS`).
  let mountedElement = $state.raw<EditorHandle['element'] | undefined>();
  let dirtyState = $state(false);
  const element = $derived(mountedElement);
  const dirty = $derived(dirtyState);
  function attach(host: HTMLElement, options: Props) {
    // Callback props are the lower-case options (`ondocumentchange`); `dirty` is tracked on the way.
    const tracked = (value: Props): EditorOptions => ({ ...svelteEditorOptions(value), onDirtyChange: (next: boolean) => { dirtyState = next; value.ondirtychange?.(next); } });
    binding = mountEditor(host, tracked(options));
    mountedElement = binding.element;
    dirtyState = binding.dirty;
    return { update(next: Props) { binding?.update(tracked(next)); }, destroy() { binding?.destroy(); binding = undefined; mountedElement = undefined; dirtyState = false; } };
  }
  export function load(input: Uint8Array | ArrayBuffer) { return handle.load(input); }
  export function save() { return handle.save(); }
  export function download(fileName?: string) { return handle.download(fileName); }
  export function openCloudFile(file: CloudOpenedFile) { return handle.openCloudFile(file); }
  export function markClean() { handle.markClean(); dirtyState = handle.dirty; }
  /** @deprecated Read the dirty property instead; kept so existing callers keep working. */
  export function isDirty() { return handle.dirty; }
  export { element, dirty };
</script>
<div use:attach={{ documentModel, fileName, reviewAuthor, reviewDisplay, themeColors, readOnly, locale, theme, showThumbnails, atomicFields, highlightEditableControls, contentLockAllowsFormatting, fieldShading, decorations, readAloud, showToolbar, hiddenActions, ribbonAddIns, collaboration, customization, storage, fileProviders, onlineVideoHosts, onlineVideoSearch, buildingBlocksStore, documentSigner, fonts, limits, ondocumentchange, ondocumenterror, ondocumentwarning, onpagechange, ondirtychange, onfilecommand, onreadonlychange, onribbonaction, onribboncustomize, onribbonaddin, oncollaborationchange, onfieldselect, onselectionchange }}></div>
