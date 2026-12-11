/* =========================================================================
 * SharePoint Server SE / 2019 REST data service (odata=verbose everywhere:
 * it is the most consistent format across on-prem builds).
 * ========================================================================= */
import type {
  AttachmentInfo, CurrentUser, IDataService, LookupItem, SpFamily, SpField, SpListInfo, UserItem
} from "./types";

const ACCEPT = "application/json;odata=verbose";

export class SpHttp {
  private digest: { value: string; expires: number } | null = null;
  constructor(public readonly webUrl: string) {
    this.webUrl = webUrl.replace(/\/$/, "");
  }

  async getDigest(): Promise<string> {
    const now = Date.now();
    if (this.digest && this.digest.expires > now + 30000) return this.digest.value;
    // a page digest is valid as long as the page is fresh; prefer the REST one (auto refresh)
    const r = await fetch(this.webUrl + "/_api/contextinfo", {
      method: "POST", credentials: "same-origin", headers: { Accept: ACCEPT }
    });
    if (!r.ok) throw new Error("Impossibile ottenere il request digest (" + r.status + ")");
    const j = await r.json();
    const info = j.d.GetContextWebInformation;
    this.digest = { value: info.FormDigestValue, expires: now + info.FormDigestTimeoutSeconds * 1000 };
    return this.digest.value;
  }

  async get<T = any>(url: string): Promise<T> {
    const r = await fetch(this.abs(url), { credentials: "same-origin", headers: { Accept: ACCEPT } });
    if (!r.ok) throw await httpError(r);
    const ct = r.headers.get("content-type") || "";
    return (ct.indexOf("json") >= 0 ? r.json() : r.text()) as Promise<T>;
  }

  async send<T = any>(url: string, body?: unknown, opts: { method?: string; merge?: boolean; raw?: boolean; contentType?: string } = {}): Promise<T> {
    const headers: Record<string, string> = { Accept: ACCEPT, "X-RequestDigest": await this.getDigest() };
    if (opts.merge) { headers["X-HTTP-Method"] = "MERGE"; headers["IF-MATCH"] = "*"; }
    if (opts.method === "DELETE") { headers["X-HTTP-Method"] = "DELETE"; headers["IF-MATCH"] = "*"; }
    let payload: BodyInit | undefined;
    if (body !== undefined) {
      if (opts.raw) { payload = body as BodyInit; if (opts.contentType) headers["Content-Type"] = opts.contentType; }
      else { payload = JSON.stringify(body); headers["Content-Type"] = opts.contentType || ACCEPT; }
    }
    const r = await fetch(this.abs(url), { method: "POST", credentials: "same-origin", headers, body: payload });
    if (!r.ok) throw await httpError(r);
    if (r.status === 204) return undefined as T;
    const ct = r.headers.get("content-type") || "";
    return (ct.indexOf("json") >= 0 ? r.json() : r.text()) as Promise<T>;
  }

  abs(url: string): string {
    return /^https?:|^\//.test(url) ? url : this.webUrl + "/" + url;
  }
}

async function httpError(r: Response): Promise<Error> {
  let msg = r.status + " " + r.statusText;
  try {
    const t = await r.text();
    const j = JSON.parse(t);
    msg = (j.error && (j.error.message && (j.error.message.value || j.error.message))) || j.error || msg;
  } catch { /* not json */ }
  const e = new Error(String(msg));
  (e as any).status = r.status;
  return e;
}

export const guidOf = (id: string) => id.replace(/[{}]/g, "");
const listUrl = (listId: string) => `_api/web/lists(guid'${guidOf(listId)}')`;
const esc = (s: string) => s.replace(/'/g, "''");

export function familyOf(typeAsString: string): SpFamily | null {
  switch (typeAsString) {
    case "Text": return "Text";
    case "Note": return "Note";
    case "Number": return "Number";
    case "Currency": return "Currency";
    case "DateTime": return "DateTime";
    case "Choice": return "Choice";
    case "MultiChoice": return "MultiChoice";
    case "Boolean": return "Boolean";
    case "Lookup": case "LookupMulti": return "Lookup";
    case "User": case "UserMulti": return "User";
    case "URL": return "Url";
    case "Calculated": return "Calculated";
    case "Attachments": return "Attachments";
    default: return null;
  }
}

export class SpRestDataService implements IDataService {
  readonly http: SpHttp;
  private listCache = new Map<string, Promise<SpListInfo>>();
  private me: Promise<CurrentUser> | null = null;

  constructor(public readonly webUrl: string) {
    this.http = new SpHttp(webUrl);
    this.webUrl = this.http.webUrl;
  }

  getCurrentUser(): Promise<CurrentUser> {
    if (!this.me)
      this.me = this.http.get("_api/web/currentuser?$select=Id,Title,LoginName,Email").then((j) => ({
        id: j.d.Id, title: j.d.Title, login: j.d.LoginName, email: j.d.Email
      }));
    return this.me;
  }

  async getLists() {
    // every visible generic list (custom lists, tasks, issues, contacts...), no document libraries
    const j = await this.http.get("_api/web/lists?$select=Id,Title&$filter=Hidden eq false and BaseType eq 0 and IsCatalog eq false&$orderby=Title");
    return j.d.results.map((l: any) => ({ id: l.Id, title: l.Title }));
  }

  getList(listId: string): Promise<SpListInfo> {
    const k = guidOf(listId).toLowerCase();
    if (!this.listCache.has(k)) {
      this.listCache.set(k, (async () => {
        const [l, f] = await Promise.all([
          this.http.get(listUrl(listId) + "?$select=Id,Title,EnableAttachments,ListItemEntityTypeFullName,RootFolder/ServerRelativeUrl&$expand=RootFolder"),
          this.http.get(listUrl(listId) + "/fields?$filter=Hidden eq false")
        ]);
        const fields: SpField[] = [];
        for (const x of f.d.results) {
          const fam = familyOf(x.TypeAsString);
          if (!fam) continue;
          if (x.ReadOnlyField && fam !== "Calculated" && fam !== "Attachments") continue;
          if (x.InternalName === "ContentType") continue;
          fields.push({
            name: x.InternalName, title: x.Title, family: fam, typeAsString: x.TypeAsString,
            required: !!x.Required, description: x.Description || undefined,
            multiple: x.TypeAsString === "MultiChoice" || x.TypeAsString === "LookupMulti" || x.TypeAsString === "UserMulti" || !!x.AllowMultipleValues,
            choices: x.Choices && x.Choices.results ? x.Choices.results : undefined,
            lookupList: x.LookupList || undefined,
            lookupField: x.LookupField || undefined,
            dateOnly: fam === "DateTime" ? x.DisplayFormat === 0 : undefined,
            richText: fam === "Note" ? !!x.RichText : undefined
          });
        }
        return {
          id: l.d.Id, title: l.d.Title, hasAttachments: l.d.EnableAttachments,
          entityType: l.d.ListItemEntityTypeFullName, rootFolder: l.d.RootFolder && l.d.RootFolder.ServerRelativeUrl,
          fields
        };
      })());
    }
    return this.listCache.get(k)!;
  }

  async getItem(list: SpListInfo, itemId: number) {
    const select: string[] = ["*"];
    const expand: string[] = [];
    list.fields.forEach((f) => {
      if (f.family === "Lookup") { select.push(`${f.name}/Id`, `${f.name}/${f.lookupField || "Title"}`); expand.push(f.name); }
      if (f.family === "User") { select.push(`${f.name}/Id`, `${f.name}/Title`, `${f.name}/Name`, `${f.name}/EMail`); expand.push(f.name); }
    });
    const q = `?$select=${select.join(",")}` + (expand.length ? `&$expand=${expand.join(",")}` : "");
    const j = await this.http.get(listUrl(list.id) + `/items(${itemId})` + q);
    return j.d as Record<string, unknown>;
  }

  async saveItem(list: SpListInfo, itemId: number, payload: Record<string, unknown>): Promise<number> {
    const body = { __metadata: { type: list.entityType }, ...payload };
    if (itemId > 0) {
      await this.http.send(listUrl(list.id) + `/items(${itemId})`, body, { merge: true });
      return itemId;
    }
    const j = await this.http.send(listUrl(list.id) + "/items", body);
    return j.d.Id;
  }

  async getAttachments(list: SpListInfo, itemId: number): Promise<AttachmentInfo[]> {
    if (!itemId) return [];
    const j = await this.http.get(listUrl(list.id) + `/items(${itemId})/AttachmentFiles?$select=FileName,ServerRelativeUrl`);
    return j.d.results.map((a: any) => ({ name: a.FileName, url: a.ServerRelativeUrl }));
  }

  async addAttachment(list: SpListInfo, itemId: number, file: File) {
    const buf = await file.arrayBuffer();
    await this.http.send(listUrl(list.id) + `/items(${itemId})/AttachmentFiles/add(FileName='${encodeURIComponent(esc(file.name))}')`,
      buf, { raw: true, contentType: "application/octet-stream" });
  }

  async deleteAttachment(list: SpListInfo, itemId: number, name: string) {
    await this.http.send(listUrl(list.id) + `/items(${itemId})/AttachmentFiles/getByFileName('${encodeURIComponent(esc(name))}')`,
      undefined, { method: "DELETE" });
  }

  async getLookupItems(listId: string, field: string, query?: string): Promise<LookupItem[]> {
    const fld = field || "Title";
    let url = listUrl(listId) + `/items?$select=Id,${fld}&$orderby=${fld}&$top=500`;
    if (query) url += `&$filter=substringof('${encodeURIComponent(esc(query))}',${fld})`;
    const j = await this.http.get(url);
    return j.d.results.map((i: any) => ({ id: i.Id, text: String(i[fld] ?? i.Id) }));
  }

  async searchUsers(query: string, groups = false): Promise<UserItem[]> {
    if (!query || query.length < 2) return [];
    const j = await this.http.send("_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser", {
      queryParams: {
        __metadata: { type: "SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters" },
        AllowEmailAddresses: false, AllowMultipleEntities: false, AllUrlZones: false,
        MaximumEntitySuggestions: 15, PrincipalSource: 15, PrincipalType: groups ? 15 : 1, QueryString: query
      }
    });
    const arr = JSON.parse(j.d.ClientPeoplePickerSearchUser) as any[];
    return arr.map((u) => ({ key: u.Key, text: u.DisplayText, email: u.EntityData && u.EntityData.Email }));
  }

  async canManageList(listId: string): Promise<boolean> {
    const j = await this.http.get(listUrl(listId) + "/EffectiveBasePermissions");
    const p = j.d.EffectiveBasePermissions;
    // SP.PermissionKind.ManageLists = 12 -> bit 11 of the Low part (0x800)
    return (Number(p.Low) & 0x800) === 0x800;
  }

  async ensureUser(login: string): Promise<number> {
    const j = await this.http.send("_api/web/ensureuser", { logonName: login });
    return j.d.Id;
  }
}
