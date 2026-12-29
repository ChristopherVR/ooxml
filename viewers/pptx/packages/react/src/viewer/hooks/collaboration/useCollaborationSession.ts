import { registerSharedSlideRoom } from 'ooxml-ui/pptx';
import { useEffect } from 'react';

import { useExternalYjsSession } from './useExternalYjsSession';
import { useYjsProvider } from './useYjsProvider';
import type { UseYjsProviderInput } from './useYjsProvider';

/** Select ownership internally without narrowing the public provider result. */
export function useCollaborationSession({ config }: UseYjsProviderInput) {
	const owned = useYjsProvider({ config: config?.externalSession ? undefined : config });
	const external = useExternalYjsSession(config?.externalSession, config?.leaveMessageOrigin);
	const { roomId, serverUrl, userName, role } = config ?? {};
	const borrowed = config?.externalSession ? external.doc : null;
	// An owned session says which room it is in as it opens; a borrowed one is told here.
	useEffect(
		() =>
			borrowed && roomId !== undefined
				? registerSharedSlideRoom(borrowed, { roomId, serverUrl, userName, role })
				: undefined,
		[borrowed, roomId, serverUrl, userName, role],
	);
	return config?.externalSession ? external : owned;
}
