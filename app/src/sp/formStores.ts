/* =========================================================================
 * Form stores
 *  - AshxFormStore:    uses the existing farm-solution endpoint
 *                      /_layouts/15/SmartForm/api.ashx (compile + publish + redirect
 *                      of the list New/Edit/Display forms).
 *  - LibraryFormStore: pure SPFx, no farm solution: one JSON file per list in the
 *                      "SmartForms" document library of the current web.
 * ========================================================================= */
import { FormDocument, FormMeta, normalizeDocument } from "../model/schema";
import { SpHttp, guidOf } from "./spRest";
import type { IFormStore, StoredFormInfo } from "./types";

export class AshxFormStore implements IFormStore {
  readonly kind = "ashx" as const;
  private api: string;
  constructor(private http: SpHttp, apiUrl?: string) {
    this.api = apiUrl || http.webUrl + "/_layouts/15/SmartForm/api.ashx";
  }

  private async post(action: string, body: unknown, qs = "") {
    const r = await fetch(`${this.api}?action=${action}${qs}`, {
      method: "POST", credentials: "same-origin",
      headers: { "Content-Type": "application/json", "X-RequestDigest": await this.http.getDigest() },
      body: JSON.stringify(body)
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) { const e = new Error(j.error || r.statusText); (e as any).errors = j.errors; throw e; }
    return j;
  }

  private async get(qs: string) {
    const r = await fetch(`${this.api}?${qs}`, { credentials: "same-origin" });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) { const e = new Error(j.error || r.statusText); (e as any).status = r.status; throw e; }
    return j;
  }

  async listForms(listId?: string): Promise<StoredFormInfo[]> {
    const j = await this.get("action=forms" + (listId ? "&list=" + encodeURIComponent(listId) : ""));
    return j.forms || [];
  }
  async load(id: string) { return normalizeDocument(await this.get("action=form&id=" + encodeURIComponent(id))); }

  async loadPublished(listId: string) {
    try {
      const j = await this.get("action=runtime&list=" + encodeURIComponent(listId));
      return normalizeDocument(j.form);
    } catch (e: any) { if (e.status === 404) return null; throw e; }
  }

  async save(doc: FormDocument) {
    const copy = { ...doc, meta: { ...doc.meta, modified: new Date().toISOString() } };
    delete copy.compiled; // compiled payload is produced server side on publish
    const j = await this.post("save", copy);
    copy.meta.id = j.id || copy.meta.id;
    return copy;
  }

  async publish(doc: FormDocument) {
    try {
      const j = await this.post("publish", { id: doc.meta.id });
      return { ok: true, message: j.message };
    } catch (e: any) { return { ok: false, message: e.message, errors: e.errors }; }
  }
  async unpublish(listId: string) { await this.post("unpublish", { list: listId }, "&list=" + encodeURIComponent(listId)); }
}

/* ------------------------------------------------------------------------
 * Light mode (SPFx only, no farm solution)
 *  - designs: one JSON file per list in the "SmartForms" library
 *  - publish: writes two CLASSIC pages in the same library (form.aspx, display.aspx)
 *    that load the engine, and points the list content types' New/Edit/Display form
 *    URLs to them. Classic pages are required: a modern page that receives ?List=&ID=
 *    fails with "NoComponentId" on SharePoint Server SE.
 *  - unpublish: restores the previous content type URLs.
 * ------------------------------------------------------------------------ */
export class LibraryFormStore implements IFormStore {
  readonly kind = "library" as const;
  private folder: Promise<string> | null = null;
  constructor(private http: SpHttp, private libraryTitle = "SmartForms", private engineBase = "") {}

  /** Creates the library on first use; returns its server relative url. */
  private ensureFolder(): Promise<string> {
    if (!this.folder) this.folder = (async () => {
      try {
        const j = await this.http.get(`_api/web/lists/getbytitle('${this.libraryTitle}')/RootFolder?$select=ServerRelativeUrl`);
        return j.d.ServerRelativeUrl as string;
      } catch (e: any) {
        if (e.status !== 404) throw e;
        await this.http.send("_api/web/lists", {
          __metadata: { type: "SP.List" }, BaseTemplate: 101, Title: this.libraryTitle,
          Description: "SmartForm: definizioni (JSON) e pagine delle form. Non modificare a mano.", Hidden: false
        });
        const j = await this.http.get(`_api/web/lists/getbytitle('${this.libraryTitle}')/RootFolder?$select=ServerRelativeUrl`);
        return j.d.ServerRelativeUrl as string;
      }
    })();
    return this.folder;
  }

  private fileName(listId: string) { return guidOf(listId).toLowerCase() + ".json"; }

  async listForms(listId?: string): Promise<StoredFormInfo[]> {
    const folder = await this.ensureFolder();
    const j = await this.http.get(`_api/web/GetFolderByServerRelativeUrl('${folder}')/Files?$select=Name,TimeLastModified`);
    const out: StoredFormInfo[] = [];
    for (const f of j.d.results) {
      if (!/\.json$/i.test(String(f.Name))) continue; // skip the .aspx pages
      const id = String(f.Name).replace(/\.json$/i, "");
      if (listId && id !== guidOf(listId).toLowerCase()) continue;
      try {
        const d = await this.load(id);
        out.push({ id, name: d.meta.name || id, listId: d.meta.listId || id, listTitle: d.meta.listTitle, published: !!d.meta.published, modified: f.TimeLastModified });
      } catch { /* skip corrupted */ }
    }
    return out;
  }

  async load(id: string) {
    const folder = await this.ensureFolder();
    const txt = await this.http.get<string | object>(`_api/web/GetFileByServerRelativeUrl('${folder}/${this.fileName(id)}')/$value`);
    return normalizeDocument(typeof txt === "string" ? JSON.parse(txt) : txt);
  }

  async loadPublished(listId: string) {
    try {
      const d = await this.load(listId);
      if (!d.meta.published) return null;
      return d.compiled ? normalizeDocument(d.compiled) : d;
    } catch (e: any) { if (e.status === 404) return null; throw e; }
  }

  async save(doc: FormDocument) {
    if (!doc.meta.listId) throw new Error("La form non è collegata a una lista.");
    const folder = await this.ensureFolder();
    // design id == list id: one design per list, deterministic file name
    const copy: FormDocument = { ...doc, meta: { ...doc.meta, id: guidOf(doc.meta.listId).toLowerCase(), modified: new Date().toISOString() } };
    if (copy.meta.published && !copy.meta.previousFormUrls) {
      // the designer does not know these values: keep the ones written by publish()
      try { copy.meta.previousFormUrls = (await this.load(doc.meta.listId)).meta.previousFormUrls; } catch { /* new file */ }
    }
    await this.http.send(`_api/web/GetFolderByServerRelativeUrl('${folder}')/Files/add(url='${this.fileName(doc.meta.listId)}',overwrite=true)`,
      JSON.stringify(copy, null, 1), { raw: true, contentType: "application/json" });
    return copy;
  }

  async publish(doc: FormDocument) {
    const listId = doc.meta.listId;
    if (!listId) return { ok: false, message: "La form non è collegata a una lista." };
    const compiled: FormDocument = JSON.parse(JSON.stringify({ ...doc, schema: "smartform-runtime/1", compiled: undefined }));
    let current: FormDocument | null = null;
    try { current = await this.load(listId); } catch { /* first publish */ }
    try {
      const pages = await this.ensurePages();
      const previous = await this.setFormUrls(listId, { newUrl: pages.form, editUrl: pages.form, displayUrl: pages.display },
        current?.meta.previousFormUrls || doc.meta.previousFormUrls);
      await this.save({ ...doc, meta: { ...doc.meta, published: true, previousFormUrls: previous }, compiled });
      return { ok: true, message: "Form pubblicata: i pulsanti Nuovo, Modifica e l'apertura degli elementi della lista ora usano la form SmartForm." };
    } catch (e: any) {
      return { ok: false, message: "Pubblicazione non completata: " + e.message, errors: e.details };
    }
  }

  async unpublish(listId: string) {
    const d = await this.load(listId);
    await this.setFormUrls(listId, null, d.meta.previousFormUrls);
    d.meta.published = false;
    delete d.meta.previousFormUrls;
    delete d.compiled;
    await this.save(d);
  }

  /* ---------------------------------------------------------------- pages */

  /** Server relative path of the current web, e.g. "/siti/comlog". */
  private webPath(): string {
    try { return new URL(this.http.webUrl || "/", window.location.origin).pathname.replace(/\/$/, ""); }
    catch { return ""; }
  }

  /** Writes form.aspx and display.aspx; returns their web-relative urls (what content types expect). */
  private async ensurePages(): Promise<{ form: string; display: string }> {
    if (!this.engineBase) throw new Error("URL del motore smartform.js sconosciuto: impossibile creare le pagine.");
    const folder = await this.ensureFolder();
    for (const [file, mode] of [["form.aspx", ""], ["display.aspx", "display"]] as const) {
      await this.http.send(`_api/web/GetFolderByServerRelativeUrl('${folder}')/Files/add(url='${file}',overwrite=true)`,
        classicPage(this.engineBase, this.libraryTitle, mode), { raw: true, contentType: "text/plain; charset=utf-8" });
    }
    const rel = folder.substring(this.webPath().length).replace(/^\//, "");
    return { form: rel + "/form.aspx", display: rel + "/display.aspx" };
  }

  /**
   * Sets (urls) or restores (urls = null) the New/Edit/Display form URLs of every
   * non-folder content type of the list. Returns the values found before the change.
   * "" means "default SharePoint form".
   */
  private async setFormUrls(listId: string, urls: { newUrl: string; editUrl: string; displayUrl: string } | null,
    keep?: FormMeta["previousFormUrls"]): Promise<FormMeta["previousFormUrls"]> {
    const base = `_api/web/lists(guid'${guidOf(listId)}')/ContentTypes`;
    const j = await this.http.get(base + "?$select=StringId,Name,NewFormUrl,EditFormUrl,DisplayFormUrl");
    const before: NonNullable<FormMeta["previousFormUrls"]> = {};
    const failed: string[] = [];
    for (const ct of j.d.results) {
      const id: string = ct.StringId;
      if (/^0x0120/i.test(id)) continue; // folders
      before[id] = { newUrl: ct.NewFormUrl || "", editUrl: ct.EditFormUrl || "", displayUrl: ct.DisplayFormUrl || "" };
      // never treat our own pages as "previous" values (re-publish)
      const prev = (keep && keep[id]) || (isSmartForm(before[id].newUrl) ? { newUrl: "", editUrl: "", displayUrl: "" } : before[id]);
      const target = urls || prev;
      await this.http.send(`${base}('${id}')`, {
        __metadata: { type: "SP.ContentType" },
        NewFormUrl: target.newUrl, EditFormUrl: target.editUrl, DisplayFormUrl: target.displayUrl
      }, { merge: true });
      const chk = await this.http.get(`${base}('${id}')?$select=NewFormUrl,EditFormUrl,DisplayFormUrl`);
      if ((chk.d.NewFormUrl || "") !== target.newUrl || (chk.d.EditFormUrl || "") !== target.editUrl || (chk.d.DisplayFormUrl || "") !== target.displayUrl)
        failed.push(ct.Name);
    }
    if (failed.length) {
      const e = new Error("SharePoint non ha accettato gli indirizzi delle form per: " + failed.join(", ") +
        ". Usa tools\\set-smartform.ps1 sul server.");
      (e as any).details = failed;
      throw e;
    }
    // first publish: remember the original values; re-publish: keep the ones saved the first time
    const out: NonNullable<FormMeta["previousFormUrls"]> = {};
    Object.keys(before).forEach((id) => {
      out[id] = (keep && keep[id]) || (isSmartForm(before[id].newUrl) ? { newUrl: "", editUrl: "", displayUrl: "" } : before[id]);
    });
    return out;
  }
}

const isSmartForm = (u: string) => /\/(form|display)\.aspx$/i.test(u) && /smartform/i.test(u);

/** Classic (web part) page: ignores ?List=&ID= unlike modern pages, so it can be a list form target. */
export function classicPage(engineBase: string, libraryTitle: string, mode: "" | "display"): string {
  const base = engineBase.replace(/\/?$/, "/");
  const js = JSON.stringify;
  return `<%@ Page language="C#" MasterPageFile="~masterurl/default.master" Inherits="Microsoft.SharePoint.WebPartPages.WebPartPage,Microsoft.SharePoint,Version=16.0.0.0,Culture=neutral,PublicKeyToken=71e9bce111e9429c" %>
<%-- Generated by SmartForm (light mode). Overwritten on every publish: do not edit. --%>
<asp:Content ContentPlaceHolderId="PlaceHolderPageTitle" runat="server">Form</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderPageTitleInTitleArea" runat="server"></asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderAdditionalPageHead" runat="server">
  <meta name="robots" content="noindex,nofollow" />
  <link rel="stylesheet" type="text/css" href="${base}smartform.css" />
  <style type="text/css">#s4-titlerow{display:none!important}#smartform-form{max-width:980px;padding:8px 0 32px}</style>
</asp:Content>
<asp:Content ContentPlaceHolderId="PlaceHolderMain" runat="server">
  <div id="smartform-form"></div>
  <script type="text/javascript" src="${base}smartform.js"></script>
  <script type="text/javascript">
    (function () {
      var q = new URLSearchParams(window.location.search);
      var ctx = window._spPageContextInfo || {};
      SmartForm.mountForm(document.getElementById("smartform-form"), {
        webUrl: ctx.webServerRelativeUrl,
        listId: q.get("List") || q.get("list") || "",
        storage: "library",
        libraryTitle: ${js(libraryTitle)},
        culture: ctx.currentUICultureName${mode ? `,
        mode: ${js(mode)}` : ""}
      });
    })();
  </script>
</asp:Content>
`;
}
