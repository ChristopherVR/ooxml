import { html, type PropertyValues } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { defineOnce } from '../../registry';
import css from './cameo-preview.css?raw';
import { cameoViewer, setCameoPicture } from './cameo-stills';
import { RIBBON_ICON_PATHS } from './ribbon-icons';

/** A press that moved this far moves the Cameo and leaves the camera as it is. */
const DRAG_SLOP = 4;
/** A camera needs a moment to find its light. */
const FIRST_PICTURE_MS = 600;
const NEXT_PICTURE_MS = 3000;
const PICTURE_WIDTH = 320;
const MISSING_MESSAGE_MS = 8000;

const cameraDevices = () => import('./camera-devices');

/**
 * The live camera of a Cameo, with the button that turns it on and the list of cameras. The camera
 * is off until the user asks for it, and off again when the Cameo leaves the page.
 */
export class PptxUiCameoPreview extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		active: { state: true },
		pending: { state: true },
		problem: { state: true },
		cameras: { state: true },
		choice: { state: true },
		cameoId: { type: String, attribute: 'cameo-id' },
		cameraLabel: { type: String, attribute: 'camera-label' },
		choiceLabel: { type: String, attribute: 'choice-label' },
		defaultLabel: { type: String, attribute: 'default-label' },
		unavailableLabel: { type: String, attribute: 'unavailable-label' },
		missingLabel: { type: String, attribute: 'missing-label' },
	};

	declare cameoId?: string;
	declare cameraLabel?: string;
	declare choiceLabel?: string;
	declare defaultLabel?: string;
	declare unavailableLabel?: string;
	declare missingLabel?: string;
	declare private active: boolean;
	declare private pending: boolean;
	/** Why there is no picture, or why it is not from the chosen camera. */
	declare private problem?: 'unavailable' | 'missing';
	declare private cameras?: MediaDeviceInfo[];
	declare private choice?: string;
	#request = 0;
	#stream: MediaStream | undefined;
	#watching: { refresh: () => void; stop: () => void } | undefined;
	#picture: ReturnType<typeof setTimeout> | undefined;
	#message: ReturnType<typeof setTimeout> | undefined;

	override connectedCallback(): void {
		super.connectedCallback();
		// Neither the camera nor its button is part of a picture or a PDF of the slide.
		this.setAttribute('data-export-ignore', 'true');
		void this.#watch();
	}

	override disconnectedCallback(): void {
		super.disconnectedCallback();
		// A redraw of the slide, or a new place in the stack, takes the element out and puts it back in
		// the same task: the camera stays on for that.
		queueMicrotask(() => {
			if (this.isConnected) return;
			this.#watching?.stop();
			this.#watching = undefined;
			this.#stop();
		});
	}

	override updated(changed: PropertyValues): void {
		// The same element for another Cameo: the camera was asked for on the first one only.
		if (changed.get('cameoId') && this.active) this.#stop();
	}

	override render() {
		const { cameras = [], choice } = this;
		return html`
			<video ?hidden=${!this.active} muted playsinline autoplay aria-hidden="true"></video>
			<div class="controls">
				<button
					type="button"
					aria-label=${this.cameraLabel ?? 'Cameo'}
					aria-pressed=${Boolean(this.active)}
					aria-disabled=${Boolean(this.pending)}
					@pointerdown=${this.#pointerDown}
					@keydown=${this.#keyDown}
					@click=${this.#click}
				>
					<svg class="camera-icon" viewBox="0 0 20 20" aria-hidden="true">
						<path d=${RIBBON_ICON_PATHS.camera}></path>
					</svg>
				</button>
				${
					cameras.length
						? html`<span class="choice">
								<select
									aria-label=${this.choiceLabel ?? 'Camera'}
									title=${this.choiceLabel ?? 'Camera'}
									@pointerdown=${(event: Event) => event.stopPropagation()}
									@click=${(event: Event) => event.stopPropagation()}
									@dblclick=${(event: Event) => event.stopPropagation()}
									@keydown=${(event: Event) => event.stopPropagation()}
									@change=${this.#choose}
								>
									<option
										value=""
										.selected=${!cameras.some(({ deviceId }) => deviceId === choice)}
									>
										${this.defaultLabel ?? 'Default camera'}
									</option>
									${cameras.map(
										({ deviceId, label }) =>
											html`<option value=${deviceId} .selected=${deviceId === choice}
												>${label}</option
											>`,
									)}
								</select>
								<svg viewBox="0 0 10 10" aria-hidden="true">
									<path d="M2 3.5 5 6.5 8 3.5"></path>
								</svg>
							</span>`
						: ''
				}
			</div>
			${this.problem ? html`<span role="status">${this.#problemText()}</span>` : ''}
		`;
	}

	#problemText(): string {
		return this.problem === 'missing'
			? (this.missingLabel ?? 'The chosen camera is not connected. Using the default camera.')
			: (this.unavailableLabel ?? 'Camera unavailable');
	}

	async #watch() {
		const view = this.ownerDocument.defaultView;
		if (!view || this.#watching) return;
		const { watchCameras } = await cameraDevices();
		if (!this.isConnected || this.#watching) return;
		this.#watching = watchCameras(view, (cameras, choice) => {
			this.cameras = cameras;
			this.choice = choice;
		});
	}

	#pointerDown = (event: PointerEvent) => {
		// In the editor a press also selects the Cameo and can move it; in a show it is the button's own.
		if (this.closest('[data-pptx-presenting]')) event.stopPropagation();
		const view = this.ownerDocument.defaultView;
		if (event.button !== 0 || !view) return;
		const released = (up: PointerEvent) => {
			if (up.pointerId !== event.pointerId) return;
			view.removeEventListener('pointerup', released, true);
			view.removeEventListener('pointercancel', released, true);
			const moved = Math.hypot(up.clientX - event.clientX, up.clientY - event.clientY);
			if (up.type === 'pointerup' && moved <= DRAG_SLOP) this.#toggle();
		};
		// On the window: an editor that captures the pointer for a move takes the click away as well.
		view.addEventListener('pointerup', released, true);
		view.addEventListener('pointercancel', released, true);
	};

	#keyDown = (event: KeyboardEvent) => {
		if (event.key === ' ' || event.key === 'Enter') event.stopPropagation();
	};

	#click = (event: MouseEvent) => {
		event.stopPropagation();
		// Only from the keyboard, or from software that presses the button: the pointer was released above.
		if (!event.detail) this.#toggle();
	};

	#toggle() {
		if (this.pending) return;
		if (!this.active) {
			void this.#start();
			return;
		}
		this.#stop();
		// Turned off on purpose: the thumbnails do not keep the picture either.
		this.#show(undefined);
	}

	#choose = async (event: Event) => {
		const id = (event.target as HTMLSelectElement).value;
		const { chooseCamera } = await cameraDevices();
		chooseCamera(id);
		if (this.active) void this.#start();
	};

	async #start() {
		this.#stop();
		this.problem = undefined;
		this.pending = true;
		const request = this.#request;
		try {
			const { openCamera } = await cameraDevices();
			const { stream, missing } = await openCamera(this.ownerDocument.defaultView!, false);
			const video = this.renderRoot.querySelector('video');
			if (request !== this.#request || !this.isConnected || !video) {
				for (const track of stream.getTracks()) track.stop();
				return;
			}
			this.#stream = stream;
			video.srcObject = stream;
			this.active = true;
			this.pending = false;
			this.#watching?.refresh();
			for (const track of stream.getTracks())
				track.addEventListener?.('ended', () => {
					// Unplugged: go on with the default camera.
					if (this.#stream === stream) void this.#start();
				});
			this.#picture = setTimeout(this.#takePicture, FIRST_PICTURE_MS);
			if (missing) {
				this.problem = 'missing';
				this.#message = setTimeout(() => (this.problem = undefined), MISSING_MESSAGE_MS);
			}
		} catch {
			if (request !== this.#request) return;
			this.#stop();
			this.problem = 'unavailable';
		}
	}

	/** A still for the thumbnails now and then: a second live picture would cost too much. */
	#takePicture = () => {
		const video = this.renderRoot.querySelector('video');
		if (video?.videoWidth && !this.ownerDocument.hidden) {
			const canvas = this.ownerDocument.createElement('canvas');
			canvas.width = PICTURE_WIDTH;
			canvas.height = Math.round((PICTURE_WIDTH * video.videoHeight) / video.videoWidth);
			canvas.getContext('2d')?.drawImage(video, 0, 0, canvas.width, canvas.height);
			this.#show(canvas.toDataURL('image/jpeg', 0.7));
		}
		this.#picture = setTimeout(this.#takePicture, NEXT_PICTURE_MS);
	};

	#show(picture: string | undefined) {
		if (this.cameoId) setCameoPicture(cameoViewer(this), this.cameoId, picture);
	}

	#stop() {
		this.#request++;
		clearTimeout(this.#picture);
		clearTimeout(this.#message);
		for (const track of this.#stream?.getTracks() ?? []) track.stop();
		this.#stream = undefined;
		const video = this.renderRoot?.querySelector('video');
		if (video) video.srcObject = null;
		this.active = false;
		this.pending = false;
	}
}

export function definePptxCameoPreview(registry: CustomElementRegistry): void {
	defineOnce(registry, 'pptx-ui-cameo-preview', () => PptxUiCameoPreview);
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-cameo-preview': PptxUiCameoPreview;
	}
}
