import { createContext, useContext } from 'react';
import { makeTranslate, type Translate } from '../shared/strings';

/** Translator for the webview. The host sends the translated strings; a missing one falls back to English. */
export const TranslateContext = createContext<Translate>(makeTranslate({}));

export function useT(): Translate {
  return useContext(TranslateContext);
}
