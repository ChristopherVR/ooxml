import type { PresentationSnapshot } from 'ooxml-ui/pptx';

/**
 * The presenter's whole-screen effects on the audience display: the blank
 * screen (B / W) and the live caption line. They cover the display, letterbox
 * bars included, so they mount on the show surface. The ink and the laser are
 * placed by fraction of the SLIDE and mount inside the slide box instead
 * (`PresentationInkMirror`).
 */
export function PresentationAudienceEffects({
	snapshot,
	hideCaption = false,
}: {
	snapshot: PresentationSnapshot;
	/** Presenter View shows the captions in its caption bar. */
	hideCaption?: boolean;
}) {
	return (
		<div className='pointer-events-none absolute inset-0 z-[75] overflow-hidden'>
			{snapshot.blackout !== 'none' && (
				<div
					data-pptx-blackout
					className={`absolute inset-0 ${snapshot.blackout === 'black' ? 'bg-black' : 'bg-white'}`}
				/>
			)}
			{!hideCaption && snapshot.subtitlesVisible && snapshot.caption && (
				<div className='absolute inset-x-[10%] bottom-8 rounded-lg bg-black/80 px-6 py-3 text-center text-xl font-medium text-white'>
					{snapshot.caption}
				</div>
			)}
		</div>
	);
}
