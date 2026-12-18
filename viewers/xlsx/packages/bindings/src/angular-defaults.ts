// The shared theme and locale defaults over Angular's injector, for both Excel components.
import { InjectionToken, computed, inject } from '@angular/core';
import { angularDefaults } from 'ooxml-ui/bindings/defaults';

/**
 * `provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))` in the providers of an
 * application, a route or a component gives every Office editor below it those values, live, where
 * its own input is not set; nested providers merge. `injectOfficeDefaults()` reads them as a signal.
 */
export const { provideOfficeDefaults, injectOfficeDefaults } = angularDefaults({
	InjectionToken,
	computed,
	inject,
});
