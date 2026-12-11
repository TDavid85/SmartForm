/* Italian CLDR data for Kendo intl (dates dd/MM/yyyy, numbers 1.234,56 €). */
import * as React from "react";
import { IntlProvider, load } from "@progress/kendo-react-intl";
import { setDisplayLocale } from "./runtime/values";
import likelySubtags from "cldr-core/supplemental/likelySubtags.json";
import currencyData from "cldr-core/supplemental/currencyData.json";
import weekData from "cldr-core/supplemental/weekData.json";
import numbers from "cldr-numbers-full/main/it/numbers.json";
import currencies from "cldr-numbers-full/main/it/currencies.json";
import caGregorian from "cldr-dates-full/main/it/ca-gregorian.json";
import dateFields from "cldr-dates-full/main/it/dateFields.json";

load(likelySubtags, currencyData, weekData, numbers, currencies, caGregorian, dateFields);

/** "it-IT", "it" -> "it"; anything else falls back to Kendo's built-in "en". */
export function kendoLocale(culture?: string): string {
  const c = (culture || (window as any)._spPageContextInfo?.currentCultureName || navigator.language || "it").toLowerCase();
  return c.startsWith("it") ? "it" : "en";
}

export function IntlRoot({ culture, children }: { culture?: string; children: React.ReactNode }) {
  const loc = kendoLocale(culture);
  setDisplayLocale(loc === "it" ? "it-IT" : undefined);
  return <IntlProvider locale={loc}>{children}</IntlProvider>;
}
