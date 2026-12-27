export type Language = 'en' | 'tr';

let current: Language = 'en';

/** English is the default, so the command line and existing reports keep their wording. */
export const setLanguage = (language: Language) => {
  current = language;
};
export const language = () => current;

/** Choose a text. Both versions sit side by side, so one cannot change without the other in view. */
export const t = (en: string, tr: string) => (current === 'tr' ? tr : en);
