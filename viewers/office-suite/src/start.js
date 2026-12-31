/**
 * The start screen on the suite root: open the integrated suite, the documentation, or one
 * product's own site (its docs and framework demos under /ooxml/<product>/, built by
 * scripts/suite/build-pages.mjs). Settings > General can skip this screen on future visits.
 * Package previews link to the bundled standalone apps instead of the separate product sites.
 * boot.js shows it before the suite loads, and the app launcher can show it again later.
 */
import { $, apps, badge, escape, tag, teamsApp } from './ui.js';
import { startIcon as icon } from './start-icons.js';
import { product, productPaths, suiteBase } from './product.js';
import { settings } from './settings.js';
import { currentTheme, setThemeMode } from './themes.js';
import { canLinkFiles, chooseAtStart, droppedFiles, pickLocalFiles } from './local-files.js';
import { reportSuiteError } from './errors.js';

/**
 * The desktop app does not bundle the sample files (scripts/suite/build-suite.mjs `--no-samples`), so
 * it offers no way to the gallery.
 */
const hasSamples = () => !globalThis.window?.__TAURI_INTERNALS__;
const descriptions = {
	docx: 'Documents',
	xlsx: 'Spreadsheets',
	pptx: 'Presentations',
	vsdx: 'Diagrams',
	teams: 'Chat and calls',
};

// The root can stay on the chooser. Once it opens the workspace, request its
// stylesheet alongside main.js. Standalone product pages already link it.
let pendingStyles;
export function workspaceStyles() {
	const template = $('workspace-styles');
	if (!template) return;
	return (pendingStyles ??= new Promise((done) => {
		function request() {
			// Retain the integrity attribute on every attempt. Reloading the page
			// instead would lose files picked from the start screen.
			const link = template.content.querySelector('link').cloneNode();
			link.onload = () => done();
			link.onerror = () => {
				link.remove();
				const panel = document.createElement('section');
				panel.className = 'workspace-retry';
				panel.innerHTML = `
					<h1>Office couldn’t load the workspace</h1>
					<p id="layout-error">Check your connection and try again.</p>
					<button class="primary" aria-describedby="layout-error">Try again</button>`;
				document.body.append(panel);
				const button = panel.querySelector('button');
				button.onclick = () => {
					panel.remove();
					request();
				};
				button.focus();
			};
			document.head.append(link);
		}
		request();
	}));
}

/**
 * Only Home asks for a destination. Refreshing a project, document or conversation
 * must follow the same route as opening its bookmark.
 */
export function needsChooser() {
	if (product || !/^https?:$/.test(location.protocol) || globalThis.ooxmlSkipStart) return false;
	if (matchMedia('(display-mode: standalone)').matches) return false;
	const url = new URL(location.href);
	// A link to open (?open=, the share target's text) goes straight to the workspace.
	const param =
		globalThis.ooxmlCloudOptions?.launchLinks?.param ??
		globalThis.ooxmlOneDriveOptions?.launchLinks?.param ??
		'open';
	if (url.searchParams.has(param) || url.searchParams.has('text')) return false;
	// So does a sample picked in the gallery (samples.js).
	if (url.searchParams.has('sample')) return false;
	if (url.searchParams.has('suite')) {
		url.searchParams.delete('suite');
		history.replaceState(null, '', url);
		return false;
	}
	return settings().showStart && (!location.hash || location.hash === '#/');
}
/**
 * @param {{ required?: boolean, onSuite?: () => void }} [options] a required start screen (before
 * the suite loads) cannot be dismissed; onSuite runs when the suite is picked
 */
export function showChooser({ required = false, onSuite } = {}) {
	const preview = !!document.querySelector('meta[name="ooxml-preview"]');
	$('start-screen')?.remove();
	const screen = document.createElement('dialog');
	screen.id = 'start-screen';
	screen.className = 'start-screen';
	if (settings().reduceMotion) screen.setAttribute('data-reduce-motion', '');
	screen.setAttribute('aria-labelledby', 'start-title');
	// Native links let visitors open a product guide beside the workspace.
	const link = (id, content, className = '') => {
		const site = id === 'vsdx' ? 'visio' : id;
		const path = preview && productPaths[id] ? `apps/${productPaths[id]}` : site;
		return `<a class="${className}" data-start="${id}" href="${escape(new URL(`${path}/`, suiteBase).href)}">${content}</a>`;
	};
	screen.innerHTML = `
		<div class="start-bar">
			<span class="start-brand"><span class="brand-symbol" aria-hidden="true"><i></i><i></i><i></i><i></i></span>OOXML Office</span>
			<nav aria-label="Resources">
				${link('docs', 'Documentation')}
				${link('releases', 'Release notes')}
			</nav>
			<a class="start-source" href="https://github.com/ChristopherVR/ooxml" target="_blank" rel="noreferrer" aria-label="Source on GitHub">
				<svg class="ui-icon" viewBox="0 0 24 24" aria-hidden="true"><use href="#start-github"/></svg><span>GitHub</span>
			</a>
			<button class="start-theme" aria-label="Switch to light mode"></button>
			${required ? '' : `<button class="start-close" aria-label="Close">${icon('close')}</button>`}
		</div>
		<div class="start-hero">
			<div class="start-copy">
				<h1 id="start-title">Your office,<br>in your browser.</h1>
				<p>Write a document, plan a budget, build a presentation or draw a diagram. Start with a template or open a file from your device.</p>
				<div class="start-actions">
					<button class="start-center" data-start="office" autofocus>${icon('grid')}Open workspace</button>
					${required ? `<button class="start-pick">${icon('open')}Open file</button>` : ''}
					${hasSamples() ? link('samples', icon('folder') + 'Sample files') : ''}
				</div>
			</div>
			<div class="start-art" aria-hidden="true"></div>
		</div>
		<section class="start-apps" aria-labelledby="start-apps-title">
			<div class="start-heading">
				<h2 id="start-apps-title">Explore the apps</h2>
				<p>${preview ? 'Preview the suite or open one app separately.' : 'Choose an app for guides and live demos.'}</p>
			</div>
			<div class="start-products">
				${[...apps, teamsApp]
					.map((app) =>
						link(
							app.id,
							`
					<span class="start-icon" aria-hidden="true">${badge(app.id)}</span>
					<span><strong>${escape(app.name)}${tag(app.tag)}</strong><small>${descriptions[app.id]}</small></span>
					${icon('forward')}`,
							'start-card',
						),
					)
					.join('')}
			</div>
		</section>`;
	const art = $('start-art');
	if (art) screen.querySelector('.start-art').append(art.content.cloneNode(true));
	screen.addEventListener('cancel', (event) => {
		if (required) event.preventDefault();
	});
	screen.addEventListener('close', () => screen.remove(), { once: true });
	if (!required) screen.querySelector('.start-close').onclick = () => screen.close();
	// Keep Tab inside the chooser, including the native links in the header and app row.
	screen.addEventListener('keydown', (event) => {
		if (event.key !== 'Tab') return;
		const controls = screen.querySelectorAll('a[href], button');
		const first = controls[0];
		const last = controls[controls.length - 1];
		if (document.activeElement !== (event.shiftKey ? first : last)) return;
		event.preventDefault();
		(event.shiftKey ? last : first).focus();
	});
	// The appearance switch: the same preference the workspace's Appearance settings keep.
	const theme = screen.querySelector('.start-theme');
	const paintTheme = () => {
		const dark = currentTheme().mode === 'dark';
		theme.innerHTML = icon(dark ? 'sun' : 'moon');
		theme.setAttribute('aria-label', dark ? 'Switch to light mode' : 'Switch to dark mode');
		theme.title = theme.getAttribute('aria-label');
	};
	theme.onclick = () => {
		setThemeMode(currentTheme().mode === 'dark' ? 'light' : 'dark');
		paintTheme();
	};
	paintTheme();
	const enter = () => {
		screen.close();
		onSuite?.();
	};
	if (required) {
		const picked = (files) => {
			if (!files.length) return;
			chooseAtStart(files);
			// A new selection takes precedence over a previous file's route on reload.
			history.replaceState(null, '', '#/');
			enter();
		};
		screen.querySelector('.start-pick').onclick = () => {
			const input = $('file-input');
			const useInput = () => {
				input.onchange = () => {
					const chosen = [...input.files];
					input.value = '';
					picked(chosen);
				};
				input.click();
			};
			if (!canLinkFiles()) return useInput();
			pickLocalFiles(input.accept).then(
				(files) => (files ? picked(files) : useInput()),
				(error) => reportSuiteError(error),
			);
		};
		screen.addEventListener('dragover', (event) => {
			if (event.dataTransfer?.types.includes('Files')) event.preventDefault();
		});
		screen.addEventListener('drop', (event) => {
			if (!event.dataTransfer?.files.length) return;
			event.preventDefault();
			picked(droppedFiles(event.dataTransfer));
		});
	}
	screen.querySelector('.start-center').onclick = enter;
	document.body.append(screen);
	screen.showModal();
	return screen;
}
export function mountStart() {
	if (product || !/^https?:$/.test(location.protocol)) return;
	if (matchMedia('(display-mode: standalone)').matches) return;
	const change = document.createElement('button');
	change.className = 'start-change';
	change.textContent = 'Product sites and demos';
	change.onclick = () => {
		// The popover closes on selection. Return focus to its trigger when the dialog closes.
		$('launcher-toggle').focus();
		showChooser();
	};
	$('app-launcher').append(change);
}
/**
 * The Resources group at the end of the sidebar: the documentation hub, the samples gallery and
 * the release notes. An installed app has no browser chrome to come back through, so it shows none
 * of them; the links open in the browser from the app launcher there instead.
 */
export function mountResources() {
	if (!/^https?:$/.test(location.protocol)) return;
	if (matchMedia('(display-mode: standalone)').matches) return;
	const rail = $('rail');
	rail.insertAdjacentHTML(
		'beforeend',
		`<span class="nav-caption">Resources</span><a class="rail-link" href="${new URL('docs/', suiteBase)}">${icon('book')}<span>Documentation</span></a>${hasSamples() ? `<a class="rail-link" href="${new URL('samples/', suiteBase)}">${icon('doc')}<span>Sample files</span></a>` : ''}<a class="rail-link" href="${new URL('releases/', suiteBase)}">${icon('news')}<span>Release notes</span></a>`,
	);
}
