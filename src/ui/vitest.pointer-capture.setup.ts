// jsdom 31.2 implements pointer capture, but only the mouse pointer (id 1) is ever active there,
// so `setPointerCapture` and `releasePointerCapture` throw `NotFoundError` for the touch and pen
// ids (and the default id 0) that tests dispatch. A browser only hands handlers live pointers, so
// make capture a no-op here, as it was before jsdom had it. A test that checks capture still spies
// on these methods.
if (typeof Element !== 'undefined') {
	const proto = Element.prototype as {
		setPointerCapture?: (pointerId: number) => void;
		releasePointerCapture?: (pointerId: number) => void;
		hasPointerCapture?: (pointerId: number) => boolean;
	};
	proto.setPointerCapture = function setPointerCapture() {};
	proto.releasePointerCapture = function releasePointerCapture() {};
	proto.hasPointerCapture = function hasPointerCapture() {
		return false;
	};
}
