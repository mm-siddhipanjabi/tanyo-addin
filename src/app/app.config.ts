import { ApplicationConfig, provideZoneChangeDetection } from '@angular/core';
import { provideHttpClient } from '@angular/common/http';
import { provideAnimations } from '@angular/platform-browser/animations';
import { providePrimeNG } from 'primeng/config';
import { MessageService } from 'primeng/api';
import { definePreset } from '@primeng/themes';
import Aura from '@primeng/themes/aura';

const TanyoTheme = definePreset(Aura, {
  components: {
    toast: {
      closeButton: { width: '1.25rem', height: '1.25rem' },
      closeIcon: { size: '0.75rem' },
    },
  },
});

export const appConfig: ApplicationConfig = {
  providers: [
    provideZoneChangeDetection({ eventCoalescing: true }),
    provideHttpClient(),
    provideAnimations(),
    providePrimeNG({ theme: { preset: TanyoTheme, options: { darkModeSelector: false } } }),
    MessageService,
  ],
};
