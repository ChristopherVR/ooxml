import {
	connectorLabelBlockStyle,
	connectorLabelContainerStyle,
	connectorLabelSegmentStyle,
} from 'ooxml-ui/pptx';
import type { TextStyle } from 'pptx-viewer-core';

export interface ConnectorTextOverlayProps {
	connectorText: string;
	connectorTextSegments: ReadonlyArray<{
		text: string;
		style?: {
			fontFamily?: string;
			fontSize?: number;
			color?: string;
			bold?: boolean;
			italic?: boolean;
			underline?: boolean;
		};
	}>;
	connectorTextStyle?: TextStyle;
}

export function ConnectorTextOverlay({
	connectorText,
	connectorTextSegments,
	connectorTextStyle,
}: ConnectorTextOverlayProps) {
	if (!connectorText || !connectorTextSegments || connectorTextSegments.length === 0) {
		return null;
	}
	return (
		<div
			className='absolute inset-0 flex items-center justify-center overflow-hidden'
			style={{
				pointerEvents: 'none',
				...connectorLabelContainerStyle(connectorTextStyle?.align),
			}}
		>
			<div
				className='px-1'
				style={{
					...connectorLabelBlockStyle(connectorTextStyle),
					whiteSpace: 'pre-wrap',
					lineHeight: 1.2,
					maxWidth: '100%',
				}}
			>
				{connectorTextSegments.map((seg, idx) => (
					<span key={idx} style={connectorLabelSegmentStyle(seg, connectorTextStyle)}>
						{seg.text}
					</span>
				))}
			</div>
		</div>
	);
}
