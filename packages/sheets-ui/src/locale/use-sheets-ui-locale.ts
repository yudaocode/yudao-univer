import { LocaleService, LocaleType } from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import { useCallback } from 'react';
import enUS from './en-US';
import zhCN from './zh-CN';

function lookupFallbackLocaleString(key: string, locale: LocaleType): string | undefined {
  const dict: Record<string, any> = locale === LocaleType.EN_US ? enUS : zhCN;
  const parts = key.split('.');
  let cur: any = dict;
  for (const part of parts) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = cur[part];
  }
  return typeof cur === 'string' ? cur : undefined;
}

export function useSheetsUILocale(): {
  t: (key: string) => string;
  currentLocale: LocaleType;
} {
  const localeService = useDependency(LocaleService);
  const currentLocale = useObservable(
    localeService.currentLocale$,
    localeService.getCurrentLocale()
  );

  const t = useCallback(
    (key: string): string => {
      try {
        const translated = localeService.t(key);
        if (translated && translated !== key) {
          return translated;
        }
      } catch {
        // Fallback when LocaleService dictionary has not yet been merged
      }
      return (
        lookupFallbackLocaleString(key, currentLocale ?? LocaleType.ZH_CN) ??
        lookupFallbackLocaleString(key, LocaleType.ZH_CN) ??
        key
      );
    },
    [localeService, currentLocale]
  );

  return { t, currentLocale: currentLocale ?? LocaleType.ZH_CN };
}
