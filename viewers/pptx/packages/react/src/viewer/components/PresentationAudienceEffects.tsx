import { laserPointerDotStyle, presentationInkPath } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';

export function PresentationAudienceEffects({ snapshot }: { snapshot: PresentationSnapshot }) {
	const strokes =
		snapshot.inkStrokes?.filter((stroke) => stroke.slideIndex === snapshot.slideIndex) ?? [];
	return (
		<div className='pointer-events-none absolute inset-0 z-[75] overflow-hidden'>
			{snapshot.blackout !== 'none' && (
				<div
					data-pptx-blackout
					className={`absolute inset-0 ${snapshot.blackout === 'black' ? 'bg-black' : 'bg-white'}`}
				/>
			)}
			<svg
				className='absolute inset-0 h-full w-full'
				viewBox='0 0 100 100'
				preserveAspectRatio='none'
				aria-hidden='true'
			>
				{strokes.map((stroke) => (
					<path
						key={stroke.id}
						d={presentationInkPath(stroke.points)}
						fill='none'
						stroke={stroke.color}
						strokeWidth={stroke.width}
						vectorEffect='non-scaling-stroke'
						strokeLinecap='round'
						strokeLinejoin='round'
						opacity={stroke.tool === 'highlighter' ? 0.42 : 1}
					/>
				))}
			</svg>
			{snapshot.pointer?.tool === 'laser' && (
				<span data-pptx-laser style={laserPointerDotStyle(snapshot.pointer)} />
			)}
			{snapshot.subtitlesVisible && snapshot.caption && (
				<div className='absolute inset-x-[10%] bottom-8 rounded-lg bg-black/80 px-6 py-3 text-center text-xl font-medium text-white'>
					{snapshot.caption}
				</div>
			)}
		</div>
	);
}
