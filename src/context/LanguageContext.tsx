import React, { createContext, useCallback, useContext, useEffect, useMemo, useState } from 'react';
import type { MainModuleId } from '../data/erpNavigation';
import {
  AppLanguage,
  MODULE_TRANSLATIONS,
  NAV_NODE_TRANSLATIONS,
  UI_TRANSLATIONS,
  UiTranslationKey,
} from '../i18n/translations';

const LS_LANGUAGE_KEY = 'mdmkt_app_language_v1';

interface LanguageContextValue {
  language: AppLanguage;
  setLanguage: (lang: AppLanguage) => void;
  toggleLanguage: () => void;
  t: (key: UiTranslationKey) => string;
  tModule: (moduleId: MainModuleId) => { title: string; subtitle: string };
  tNav: (nodeId: string, fallback: string) => string;
}

const LanguageContext = createContext<LanguageContextValue | null>(null);

function readInitialLanguage(): AppLanguage {
  try {
    const saved = localStorage.getItem(LS_LANGUAGE_KEY);
    if (saved === 'en' || saved === 'id') return saved;
  } catch {
    // Ignore storage restriction
  }
  return 'id';
}

export const LanguageProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [language, setLanguageState] = useState<AppLanguage>(readInitialLanguage);

  const setLanguage = useCallback((lang: AppLanguage) => {
    setLanguageState(lang);
    try {
      localStorage.setItem(LS_LANGUAGE_KEY, lang);
    } catch {
      // Ignore storage restriction
    }
  }, []);

  const toggleLanguage = useCallback(() => {
    setLanguageState((prev) => {
      const next: AppLanguage = prev === 'id' ? 'en' : 'id';
      try {
        localStorage.setItem(LS_LANGUAGE_KEY, next);
      } catch {
        // Ignore storage restriction
      }
      return next;
    });
  }, []);

  useEffect(() => {
    if (typeof document !== 'undefined') {
      document.documentElement.lang = language;
    }
  }, [language]);

  const value = useMemo<LanguageContextValue>(() => {
    const uiDict = UI_TRANSLATIONS[language];
    const modDict = MODULE_TRANSLATIONS[language];
    const navDict = NAV_NODE_TRANSLATIONS[language];

    return {
      language,
      setLanguage,
      toggleLanguage,
      t: (key: UiTranslationKey) => uiDict[key] ?? UI_TRANSLATIONS.id[key] ?? key,
      tModule: (moduleId: MainModuleId) =>
        modDict[moduleId] ?? MODULE_TRANSLATIONS.id[moduleId],
      tNav: (nodeId: string, fallback: string) => navDict[nodeId] ?? fallback,
    };
  }, [language, setLanguage, toggleLanguage]);

  return <LanguageContext.Provider value={value}>{children}</LanguageContext.Provider>;
};

export function useLanguage(): LanguageContextValue {
  const ctx = useContext(LanguageContext);
  if (!ctx) {
    return {
      language: 'id',
      setLanguage: () => {},
      toggleLanguage: () => {},
      t: (key) => UI_TRANSLATIONS.id[key] ?? key,
      tModule: (moduleId) => MODULE_TRANSLATIONS.id[moduleId],
      tNav: (nodeId, fallback) => NAV_NODE_TRANSLATIONS.id[nodeId] ?? fallback,
    };
  }
  return ctx;
}
