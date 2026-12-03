/**
 * File > Account: the host-supplied profile (`customization.account`, nothing is fetched) and the
 * storage linked through the host's `fileProviders` ("Connected services").
 */
import { defineConnectedServices, type OfficeUiConnectedServices } from '../../controls';
import { connectedServicesLabels } from '../../files/connected-services-labels';
import { heading, paragraph, primary, type PageContext } from './parts';
import { EMPTY_EXCEL_CUSTOMIZATION } from '../customization';
import { safeLinkUrl } from '../help-links';

export function renderAccount(page: PageContext): void {
	const { t, host, doc } = page;
	const nodes: HTMLElement[] = [heading(page, t('Account'))];
	const profile = (host.customization?.() ?? EMPTY_EXCEL_CUSTOMIZATION).account;
	if (profile) {
		const card = doc.createElement('section');
		card.className = 'xve-account-profile';
		card.setAttribute('aria-label', t('Profile'));
		const avatarUrl = profile.avatarUrl ? safeLinkUrl(profile.avatarUrl, ['https:']) : undefined;
		if (avatarUrl) {
			const img = doc.createElement('img');
			img.className = 'xve-account-avatar';
			img.alt = '';
			img.src = avatarUrl;
			img.referrerPolicy = 'no-referrer';
			card.append(img);
		}
		const name = doc.createElement('h3');
		name.textContent = profile.name;
		card.append(name);
		for (const line of [profile.email, profile.organization])
			if (line) card.append(paragraph(page, line));
		const manage = profile.manageUrl ? safeLinkUrl(profile.manageUrl, ['https:']) : undefined;
		if (manage)
			card.append(
				primary(page, t('Manage Account'), () => {
					doc.defaultView?.open(manage, '_blank', 'noopener,noreferrer');
				}),
			);
		if (profile.signOut) {
			const signOut = profile.signOut;
			card.append(primary(page, t('Sign Out'), () => signOut()));
		}
		nodes.push(card);
	}
	if (host.fileProviders?.().length) {
		defineConnectedServices();
		const services = doc.createElement('office-ui-connected-services') as OfficeUiConnectedServices;
		services.providers = host.fileProviders?.() ?? [];
		services.labels = connectedServicesLabels(t);
		nodes.push(services);
	}
	page.content.replaceChildren(...nodes);
}
