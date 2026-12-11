/* =========================================================================
 * Public entry point of smartform.js  ->  window.SmartForm
 *
 *   SmartForm.mountDesigner(el, { webUrl, listId, storage })
 *   SmartForm.mountForm(el, { webUrl, listId, mode, itemId, storage })
 *   SmartForm.unmount(el)
 *
 * storage: "ashx"    -> /_layouts/15/SmartForm/api.ashx (farm solution, publish = list form redirect)
 *          "library" -> JSON files in the "SmartForms" library (pure SPFx, no farm solution)
 *          "mock"    -> in-browser demo
 * Used by the SPFx 1.4.1 host web part, by form.aspx/designer.aspx, or by any page.
 * ========================================================================= */
import * as React from "react";
import { createRoot, Root } from "react-dom/client";
import "./kendo-theme.scss";
import "./smartform.css";
import { Designer } from "./designer/Designer";
import { FormsHome } from "./designer/FormsHome";
import { IntlRoot } from "./intl";
import { FormHost } from "./FormHost";
import { SpRestDataService } from "./sp/spRest";
import { AshxFormStore, LibraryFormStore } from "./sp/formStores";
import { MockDataService, MockFormStore } from "./sp/mock";
import type { IDataService, IFormStore } from "./sp/types";
import type { FormDocument, ViewName } from "./model/schema";

export type StorageKind = "ashx" | "library" | "mock";

export interface MountOptions {
  webUrl?: string;
  /** list guid; empty = from ?List= (designer: "Form del sito" page when missing) */
  listId: string;
  storage?: StorageKind;
  apiUrl?: string;
  libraryTitle?: string;
  /** Folder of smartform.js (default: where this bundle was loaded from). */
  engineUrl?: string;
  /** e.g. "it-IT"; default: SharePoint page culture */
  culture?: string;
}
export interface FormMountOptions extends MountOptions {
  mode?: ViewName;
  itemId?: number;
  doc?: FormDocument;
  onClose?: (r: { saved: boolean; itemId?: number }) => void;
}

const roots = new WeakMap<Element, Root>();

/** Folder this bundle was loaded from (used to generate the light-mode classic pages). */
const ENGINE_BASE: string = (() => {
  try {
    const src = (document.currentScript as HTMLScriptElement | null)?.src || "";
    return src ? src.substring(0, src.lastIndexOf("/") + 1) : "";
  } catch { return ""; }
})();

function services(o: MountOptions): { ds: IDataService; store: IFormStore } {
  if (o.storage === "mock") return { ds: new MockDataService(), store: new MockFormStore() };
  const web = o.webUrl || (window as any)._spPageContextInfo?.webServerRelativeUrl || "";
  const ds = new SpRestDataService(web);
  const store = o.storage === "library"
    ? new LibraryFormStore(ds.http, o.libraryTitle || "SmartForms", o.engineUrl || ENGINE_BASE)
    : new AshxFormStore(ds.http, o.apiUrl);
  return { ds, store };
}

const guards = new WeakMap<Element, () => void>();

/**
 * Classic SharePoint pages wrap the whole page in one ASP.NET <form>. Kendo buttons render as
 * type="submit" and Enter in an input submits implicitly: both would post the page back
 * (reload) instead of running our handlers. Block any submit that comes from inside our root.
 */
function guardAspNetForm(el: Element) {
  const form = el.closest("form");
  if (!form || guards.has(el)) return;
  const onSubmit = (e: Event) => {
    const by = (e as SubmitEvent).submitter || document.activeElement;
    if (by && el.contains(by)) { e.preventDefault(); e.stopImmediatePropagation(); }
  };
  const onClick = (e: Event) => {
    const b = (e.target as Element | null)?.closest?.("button");
    if (b && el.contains(b) && !b.hasAttribute("data-sf-submit") && b.type === "submit") b.type = "button";
  };
  // Enter in a single-line input would "click" the first submit button (implicit submission = Save)
  const onKey = (e: Event) => {
    const k = e as KeyboardEvent;
    const t = k.target as HTMLElement | null;
    if (k.key === "Enter" && t && t.tagName === "INPUT" && !k.defaultPrevented) k.preventDefault();
  };
  form.addEventListener("submit", onSubmit, true);
  el.addEventListener("click", onClick, true); // runs before the default action
  el.addEventListener("keydown", onKey);       // bubble phase: Kendo popups (dropdowns) handle Enter first
  guards.set(el, () => {
    form.removeEventListener("submit", onSubmit, true);
    el.removeEventListener("click", onClick, true);
    el.removeEventListener("keydown", onKey);
  });
}

function render(el: Element, node: React.ReactNode) {
  let r = roots.get(el);
  if (!r) { r = createRoot(el); roots.set(el, r); }
  guardAspNetForm(el);
  el.classList.add("smartform-root");
  r.render(node);
}

const listFromUrl = () => { const q = new URLSearchParams(window.location.search); return q.get("List") || q.get("list") || ""; };

/** Designer for one list; with no list it shows "Form del sito" (all lists) and keeps ?List= in the url. */
function DesignerApp({ ds, store, fixedList, formId, onClose }: { ds: IDataService; store: IFormStore; fixedList: string; formId?: string; onClose?: () => void }) {
  const [listId, setListId] = React.useState(fixedList || listFromUrl());
  React.useEffect(() => {
    if (fixedList) return;
    const h = () => setListId(listFromUrl());
    window.addEventListener("popstate", h);
    return () => window.removeEventListener("popstate", h);
  }, [fixedList]);
  const go = (id: string) => {
    const u = new URL(window.location.href);
    if (id) u.searchParams.set("List", id); else u.searchParams.delete("List");
    window.history.pushState(null, "", u.toString());
    setListId(id);
  };
  if (!listId) return <FormsHome ds={ds} store={store} onOpen={go} />;
  return <Designer key={listId} ds={ds} store={store} listId={listId} formId={formId}
    onClose={onClose} onHome={fixedList ? undefined : () => go("")} />;
}

export function mountDesigner(el: Element, o: MountOptions & { formId?: string; onClose?: () => void }) {
  const { ds, store } = services(o);
  render(el, <IntlRoot culture={o.culture}><DesignerApp ds={ds} store={store} fixedList={o.listId} formId={o.formId} onClose={o.onClose} /></IntlRoot>);
}

export function mountForm(el: Element, o: FormMountOptions) {
  const { ds, store } = services(o);
  const q = new URLSearchParams(window.location.search);
  const itemId = o.itemId ?? (Number(q.get("ID") || q.get("id") || 0) || 0);
  // list forms opened from the list buttons carry ?List={guid}
  const listId = o.listId || q.get("List") || q.get("list") || "";
  if (!listId) { el.textContent = "SmartForm: nessuna lista indicata (parametro ?List= mancante)."; return; }
  render(el, <IntlRoot culture={o.culture}><FormHost ds={ds} store={store} listId={listId} mode={o.mode} itemId={itemId} doc={o.doc} onClose={o.onClose} /></IntlRoot>);
}

export function unmount(el: Element) {
  const r = roots.get(el);
  if (r) { r.unmount(); roots.delete(el); }
  const g = guards.get(el);
  if (g) { g(); guards.delete(el); }
}

export const version = "2.0.0";

/* auto-boot for classic pages: <div data-smartform-form data-list="{guid}" data-mode="new"></div> */
function autoBoot() {
  document.querySelectorAll<HTMLElement>("[data-smartform-form],[data-smartform-designer]").forEach((el) => {
    if (roots.has(el)) return;
    const opts = { listId: el.dataset.list || "", storage: (el.dataset.storage as StorageKind) || "ashx", webUrl: el.dataset.web };
    if (el.hasAttribute("data-smartform-designer")) mountDesigner(el, opts);
    else mountForm(el, { ...opts, mode: el.dataset.mode as ViewName, itemId: el.dataset.item ? Number(el.dataset.item) : undefined });
  });
}
if (typeof document !== "undefined") {
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", autoBoot);
  else setTimeout(autoBoot, 0);
}
