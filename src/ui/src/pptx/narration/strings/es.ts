import type { NarrationStrings } from './en';

export const strings: NarrationStrings = {
	title: 'Grabar presentación',
	intro:
		'Hable mientras se muestra la presentación. Lo que diga en cada diapositiva se guarda con ella y se reproduce solo la próxima vez que se muestre.',
	replaces:
		'La nueva grabación sustituye la narración y el intervalo de cada diapositiva que muestre. Las demás diapositivas no cambian.',
	private:
		'El micrófono solo está activo mientras se muestra la presentación. El sonido se guarda en esta presentación.',
	shared: 'Todas las personas de esta sesión compartida reciben también la narración.',
	start: 'Empezar a grabar',
	pause: 'Pausar',
	resume: 'Continuar',
	stop: 'Detener la grabación',
	listening: 'Grabando',
	paused: 'En pausa',
	time: '{slide} en esta diapositiva, {total} en total',
	ready: 'El micrófono está listo.',
	denied: 'El micrófono está bloqueado. Permítalo en esta página para grabar una narración.',
	noMicrophone: 'No se encontró ningún micrófono.',
	unsupported: 'Este navegador no permite que la página use el micrófono aquí.',
	noShow: 'La presentación no se inició.',
	captionsOn:
		'Los subtítulos en directo están activados. Pueden enviar su voz al fabricante de este navegador.',
	lost: 'El micrófono ya no está disponible. Se conserva lo que ha grabado hasta ahora.',
	quiet: 'Todavía no se ha oído ningún sonido. Compruebe el micrófono.',
	result: 'Narración grabada',
	keepQuestion:
		'¿Conservarla en estas diapositivas? Al cerrar esta ventana también se conserva, y puede deshacerlo en un solo paso.',
	preparing: 'Preparando el sonido: {done} de {count}',
	slide: 'Diapositiva {number}: {time}',
	nothing: 'No se grabó nada.',
	silent: 'No se oyó ningún sonido en esta diapositiva.',
	noSound: 'No se pudo guardar el sonido. Solo se conserva el tiempo.',
	noSoundKept: 'No se pudo guardar el sonido. La diapositiva conserva la narración que tenía.',
	partial: 'El sonido termina antes que la diapositiva.',
	tooLarge:
		'El sonido es demasiado grande para esta sesión compartida. Permanece en su copia, pero los demás no lo reciben.',
	gone: 'Esta diapositiva ya no está en la presentación.',
	readOnly:
		'Esta presentación no se puede modificar en este momento. Vuelva a intentarlo cuando se pueda o descarte la grabación.',
	keep: 'Conservar',
	discard: 'Descartar',
	close: 'Cerrar',
	narration: 'Narración',
};
