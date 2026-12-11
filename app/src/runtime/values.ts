/* =========================================================================
 * Value model + conversion between form values and SharePoint REST payloads.
 * Form values are keyed by node key; SharePoint columns by internal name.
 * ========================================================================= */
import type { FormNode, RuleCondition, TableColumn } from "../model/schema";
import type { AttachmentInfo, IDataService, LookupItem, SpField, SpListInfo, UserItem } from "../sp/types";

export interface UrlValue { url: string; desc: string; }
export interface AttachmentsValue { existing: AttachmentInfo[]; added: File[]; removed: string[]; }
export type FormValues = Record<string, any>;

export interface RuntimeCtx {
  mode: "new" | "edit" | "display";
  userName: string;
  userId: number;
  listId: string;
  itemId: number;
}

/* ------------------------------------------------------------ tokens */

const isoDate = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;

/** {currentUser} {userId} {today} {now} {listId} - same tokens as the legacy runtime. */
export function tokenize(v: unknown, ctx: RuntimeCtx): unknown {
  if (typeof v !== "string") return v;
  return v.replace(/\{currentUser\}/g, ctx.userName || "")
    .replace(/\{userId\}/g, String(ctx.userId || ""))
    .replace(/\{today\}/g, isoDate(new Date()))
    .replace(/\{now\}/g, new Date().toISOString())
    .replace(/\{listId\}/g, ctx.listId || "");
}

/* ------------------------------------------------------------ helpers */

let displayLocale: string | undefined = "it-IT";
export function setDisplayLocale(l?: string) { displayLocale = l; }

export function isEmpty(v: unknown): boolean {
  if (v == null || v === "") return true;
  if (Array.isArray(v)) return v.length === 0;
  if (v instanceof Date) return isNaN(v.getTime());
  if (typeof v === "object") {
    const o = v as any;
    if ("url" in o) return !o.url;
    if ("existing" in o) return o.existing.length - o.removed.length + o.added.length <= 0;
  }
  return false;
}

/** Text used for rule comparisons and the display view. */
export function displayText(node: FormNode, v: any): string {
  if (v == null) return "";
  if (Array.isArray(v)) return v.map((x) => displayText(node, x)).join("; ");
  if (v instanceof Date) {
    if (node.type === "time") return v.toTimeString().substring(0, 5);
    return node.type === "dateTime"
      ? v.toLocaleString(displayLocale, { dateStyle: "short", timeStyle: "short" } as Intl.DateTimeFormatOptions)
      : v.toLocaleDateString(displayLocale);
  }
  if (typeof v === "boolean") return v ? "Sì" : "No";
  if (typeof v === "object") return v.text ?? v.desc ?? v.url ?? "";
  if (typeof v === "number") {
    if (node.type === "currency") return v.toLocaleString(displayLocale, { style: "currency", currency: node.props.currency || "EUR" });
    return v.toLocaleString(displayLocale, node.props.decimals != null ? { minimumFractionDigits: node.props.decimals, maximumFractionDigits: node.props.decimals } : undefined);
  }
  return String(v);
}

function ruleValue(node: FormNode | undefined, v: any): string | string[] {
  if (!node) return v == null ? "" : String(v);
  if (Array.isArray(v)) return v.map((x) => (typeof x === "object" && x ? (x.text ?? "") : String(x)));
  if (v instanceof Date) return node.type === "time" ? v.toTimeString().substring(0, 5) : isoDate(v);
  if (typeof v === "boolean") return v ? "true" : "false";
  if (v && typeof v === "object") return v.text ?? v.url ?? "";
  return v == null ? "" : String(v);
}

/** Evaluates a rule list ([{field, op, value, logic}]). Empty list -> true. */
export function evalRule(expr: RuleCondition[] | undefined, values: FormValues, nodes: Record<string, FormNode>, ctx: RuntimeCtx): boolean {
  if (!Array.isArray(expr) || !expr.length) return true;
  let result = true;
  expr.forEach((r, i) => {
    const raw = values[r.field];
    const v = ruleValue(nodes[r.field], raw);
    const t = r.value != null ? String(tokenize(r.value, ctx)) : "";
    let ok = false;
    switch (r.op) {
      case "eq": ok = Array.isArray(v) ? v.length === 1 && v[0] === t : v === t; break;
      case "neq": ok = Array.isArray(v) ? !(v.length === 1 && v[0] === t) : v !== t; break;
      case "contains": ok = Array.isArray(v) ? v.indexOf(t) >= 0 : v.toLowerCase().indexOf(t.toLowerCase()) >= 0; break;
      case "empty": ok = isEmpty(raw); break;
      case "notempty": ok = !isEmpty(raw); break;
      case "gt": ok = cmp(v, t) > 0; break;
      case "lt": ok = cmp(v, t) < 0; break;
    }
    result = i === 0 ? ok : r.logic === "or" ? result || ok : result && ok;
  });
  return result;
}

function cmp(a: string | string[], b: string): number {
  const s = Array.isArray(a) ? a[0] || "" : a;
  const na = Number(s), nb = Number(b);
  if (s !== "" && b !== "" && !isNaN(na) && !isNaN(nb)) return na - nb;
  return s < b ? -1 : s > b ? 1 : 0; // ISO dates compare lexically
}

/* ------------------------------------------------------------ defaults */

export function defaultValue(node: FormNode, ctx: RuntimeCtx, me?: UserItem): any {
  const p = node.props || {};
  const d = tokenize(p.defaultValue, ctx);
  switch (node.type) {
    case "boolean": return d === true || d === "true" || d === "1";
    case "number": case "currency": case "rating": return d === undefined || d === "" ? null : Number(d);
    case "date": case "dateTime":
      if (d === "{today}" || d === "today") return new Date();
      return d ? new Date(String(d)) : null;
    case "time": return d ? parseTime(String(d)) : null;
    case "choice": return p.multiple ? (d ? String(d).split(";").map((s) => s.trim()) : []) : (d ?? null);
    case "user": return d === "me" && me ? (p.multiple ? [me] : me) : p.multiple ? [] : null;
    case "lookup": return p.multiple ? [] : null;
    case "url": return { url: "", desc: "" };
    case "attachments": return { existing: [], added: [], removed: [] } as AttachmentsValue;
    case "table": return [];
    default: return d ?? "";
  }
}

export function parseTime(s: string): Date | null {
  const m = /^(\d{1,2}):(\d{2})/.exec(s);
  if (!m) return null;
  const d = new Date(1970, 0, 1, Number(m[1]), Number(m[2]));
  return d;
}

/* ------------------------------------------------------------ SP -> form */

export function fromItem(node: FormNode, field: SpField | undefined, item: Record<string, any>): any {
  const name = node.bind?.field;
  if (!name) return undefined;
  const raw = item[name];
  switch (node.type) {
    case "number": case "currency": case "rating": return raw == null ? null : Number(raw);
    case "boolean": return !!raw;
    case "date": case "dateTime": return raw ? new Date(raw) : null;
    case "time": return raw ? parseTime(String(raw)) : null;
    case "choice":
      if (raw && raw.results) return raw.results;
      return node.props.multiple ? (raw ? [raw] : []) : raw ?? null;
    case "lookup": {
      const disp = field?.lookupField || node.bind?.displayField || "Title";
      const one = (x: any): LookupItem => ({ id: x.Id ?? x.ID, text: String(x[disp] ?? x.Title ?? x.Id) });
      if (raw && raw.results) return raw.results.map(one);
      if (raw && (raw.Id || raw.ID)) return node.props.multiple ? [one(raw)] : one(raw);
      return node.props.multiple ? [] : null;
    }
    case "user": {
      const one = (x: any): UserItem => ({ id: x.Id, key: x.Name || "", text: x.Title, email: x.EMail });
      if (raw && raw.results) return raw.results.map(one);
      if (raw && raw.Id) return node.props.multiple ? [one(raw)] : one(raw);
      return node.props.multiple ? [] : null;
    }
    case "url": return raw ? { url: raw.Url || "", desc: raw.Description || "" } : { url: "", desc: "" };
    case "table":
      try { return raw ? JSON.parse(raw) : []; } catch { return []; }
    default: return raw ?? "";
  }
}

/* ------------------------------------------------------------ form -> SP */

async function userId(ds: IDataService, u: UserItem): Promise<number> {
  return u.id ? u.id : ds.ensureUser(u.key);
}

/** Builds the REST payload for all bound fields (attachments handled separately). */
export async function toPayload(nodes: FormNode[], list: SpListInfo, values: FormValues, ds: IDataService): Promise<Record<string, unknown>> {
  const out: Record<string, unknown> = {};
  const byName = new Map(list.fields.map((f) => [f.name, f] as [string, SpField]));
  for (const n of nodes) {
    const name = n.bind?.field;
    if (!name || n.type === "attachments") continue;
    const f = byName.get(name);
    if (!f || f.family === "Calculated" || f.family === "ReadOnly") continue;
    const v = values[n.key];
    switch (f.family) {
      case "Number": case "Currency": out[name] = v == null || v === "" ? null : Number(v); break;
      case "Boolean": out[name] = !!v; break;
      case "DateTime":
        out[name] = v instanceof Date && !isNaN(v.getTime())
          ? (f.dateOnly ? new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), 12)).toISOString() : v.toISOString())
          : null;
        break;
      case "MultiChoice":
        out[name] = { __metadata: { type: "Collection(Edm.String)" }, results: Array.isArray(v) ? v : v ? [v] : [] };
        break;
      case "Lookup":
        if (f.multiple) out[name + "Id"] = { results: (Array.isArray(v) ? v : v ? [v] : []).map((x: LookupItem) => x.id) };
        else out[name + "Id"] = v ? (Array.isArray(v) ? v[0]?.id ?? null : v.id) : null;
        break;
      case "User": {
        const arr: UserItem[] = Array.isArray(v) ? v : v ? [v] : [];
        const ids = await Promise.all(arr.map((u) => userId(ds, u)));
        out[name + "Id"] = f.multiple ? { results: ids } : ids[0] ?? null;
        break;
      }
      case "Url":
        out[name] = v && v.url ? { __metadata: { type: "SP.FieldUrlValue" }, Url: v.url, Description: v.desc || v.url } : null;
        break;
      default:
        if (n.type === "table") out[name] = JSON.stringify(v || []);
        else if (n.type === "time") out[name] = v instanceof Date ? v.toTimeString().substring(0, 5) : null;
        else if (Array.isArray(v)) out[name] = v.join(";");
        else out[name] = v == null ? null : String(v);
    }
  }
  return out;
}

export function tableColumns(node: FormNode): TableColumn[] {
  return (node.columns as TableColumn[]) || [];
}

/**
 * ?Source= as sent by SharePoint list buttons is often encoded twice
 * (https%253A%252F%252F...). Returns a same-origin url to go back to, or null.
 */
export function safeSourceUrl(raw: string | null | undefined): string | null {
  if (!raw) return null;
  let s = raw;
  for (let i = 0; i < 3 && /%[0-9a-f]{2}/i.test(s); i++) {
    try { s = decodeURIComponent(s); } catch { break; }
  }
  try {
    const u = new URL(s, window.location.origin);
    if (u.origin !== window.location.origin || !/^https?:$/.test(u.protocol)) return null;
    return u.pathname + u.search + u.hash;
  } catch { return null; }
}
