import type { NarrationStrings } from './en';

export const strings: NarrationStrings = {
	title: 'Enregistrer le diaporama',
	intro:
		'Parlez pendant le diaporama. Ce que vous dites sur chaque diapositive est conservé avec elle et est lu automatiquement lors du prochain diaporama.',
	replaces:
		'Le nouvel enregistrement remplace la narration et le minutage de chaque diapositive affichée. Les autres diapositives ne changent pas.',
	private:
		'Le microphone n’est actif que pendant le diaporama. Le son est conservé dans cette présentation.',
	shared: 'Tous les participants de cette session partagée reçoivent aussi la narration.',
	start: 'Commencer l’enregistrement',
	pause: 'Pause',
	resume: 'Reprendre',
	stop: 'Arrêter l’enregistrement',
	listening: 'Enregistrement en cours',
	paused: 'En pause',
	time: '{slide} sur cette diapositive, {total} au total',
	ready: 'Le microphone est prêt.',
	denied:
		'Le microphone est bloqué. Autorisez-le pour cette page afin d’enregistrer une narration.',
	noMicrophone: 'Aucun microphone n’a été trouvé.',
	unsupported: 'Ce navigateur ne permet pas à la page d’utiliser le microphone ici.',
	noShow: 'Le diaporama n’a pas démarré.',
	captionsOn:
		'Les sous-titres en direct sont activés. Ils peuvent envoyer votre voix à l’éditeur de ce navigateur.',
	lost: 'Le microphone n’est plus disponible. Ce que vous avez enregistré jusqu’ici est conservé.',
	quiet: 'Aucun son n’a encore été entendu. Vérifiez le microphone.',
	result: 'Narration enregistrée',
	keepQuestion:
		'La conserver pour ces diapositives ? Fermer cette fenêtre la conserve aussi, et vous pouvez l’annuler en une seule étape.',
	preparing: 'Préparation du son : {done} sur {count}',
	slide: 'Diapositive {number} : {time}',
	nothing: 'Rien n’a été enregistré.',
	silent: 'Aucun son n’a été entendu sur cette diapositive.',
	noSound: 'Le son n’a pas pu être enregistré. Seule la durée est conservée.',
	noSoundKept:
		'Le son n’a pas pu être enregistré. La diapositive conserve la narration qu’elle avait.',
	partial: 'Le son se termine avant la diapositive.',
	tooLarge:
		'Le son est trop volumineux pour cette session partagée. Il reste dans votre copie, mais les autres ne le reçoivent pas.',
	gone: 'Cette diapositive n’est plus dans la présentation.',
	readOnly:
		'Cette présentation ne peut pas être modifiée pour le moment. Réessayez dès que ce sera possible ou abandonnez l’enregistrement.',
	keep: 'Conserver',
	discard: 'Ignorer',
	close: 'Fermer',
	narration: 'Narration',
};
