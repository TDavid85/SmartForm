/* In-browser mock of SharePoint (demo + local development, no server needed). */
import { FormDocument, normalizeDocument } from "../model/schema";
import type { AttachmentInfo, IDataService, IFormStore, LookupItem, SpListInfo, StoredFormInfo, UserItem } from "./types";

const LIST: SpListInfo = {
  id: "{6a3f0c2e-1111-4a8b-9c1d-000000000001}",
  title: "Richieste ferie",
  hasAttachments: true,
  entityType: "SP.Data.RichiesteFerieListItem",
  fields: [
    { name: "Title", title: "Oggetto", family: "Text", typeAsString: "Text", required: true },
    { name: "Richiedente", title: "Richiedente", family: "User", typeAsString: "User" },
    { name: "Reparto", title: "Reparto", family: "Choice", typeAsString: "Choice", choices: ["Amministrazione", "IT", "Produzione", "Vendite"] },
    { name: "Tipologia", title: "Tipologia", family: "Choice", typeAsString: "Choice", choices: ["Ferie", "Permesso", "Malattia"] },
    { name: "DataInizio", title: "Data inizio", family: "DateTime", typeAsString: "DateTime", dateOnly: true, required: true },
    { name: "DataFine", title: "Data fine", family: "DateTime", typeAsString: "DateTime", dateOnly: true },
    { name: "Giorni", title: "Giorni", family: "Number", typeAsString: "Number" },
    { name: "Rimborso", title: "Rimborso spese", family: "Currency", typeAsString: "Currency" },
    { name: "Urgente", title: "Urgente", family: "Boolean", typeAsString: "Boolean" },
    { name: "Note", title: "Note", family: "Note", typeAsString: "Note" },
    { name: "Progetto", title: "Progetto", family: "Lookup", typeAsString: "Lookup", lookupList: "{proj}", lookupField: "Title" },
    { name: "Approvatori", title: "Approvatori", family: "User", typeAsString: "UserMulti", multiple: true },
    { name: "Sito", title: "Link documentazione", family: "Url", typeAsString: "URL" }
  ]
};

const MOCK_LISTS = [
  { id: LIST.id, title: LIST.title },
  { id: "{6a3f0c2e-1111-4a8b-9c1d-000000000002}", title: "Richieste acquisto" },
  { id: "{6a3f0c2e-1111-4a8b-9c1d-000000000003}", title: "Segnalazioni IT" }
];

const USERS: UserItem[] = [
  "Mario Rossi", "Giulia Bianchi", "Luca Verdi", "Francesca Neri", "Paolo Gallo", "Sara Conti", "Marco Ferrari"
].map((t, i) => ({ id: i + 10, key: "i:0#.w|contoso\\" + t.toLowerCase().replace(" ", "."), text: t, email: t.toLowerCase().replace(" ", ".") + "@contoso.local" }));

const PROJECTS: LookupItem[] = ["Migrazione SP SE", "Portale HR", "CRM 2027", "Intranet", "Data Warehouse"].map((t, i) => ({ id: i + 1, text: t }));

const delay = <T,>(v: T, ms = 150) => new Promise<T>((r) => setTimeout(() => r(v), ms));

export class MockDataService implements IDataService {
  readonly webUrl = "/sites/demo";
  private items = new Map<number, Record<string, unknown>>();
  private files = new Map<number, AttachmentInfo[]>();
  private nextId = 2;

  constructor() {
    this.items.set(1, {
      Id: 1, Title: "Ferie estive", Reparto: "IT", Tipologia: "Ferie", DataInizio: "2027-08-02T00:00:00Z", DataFine: "2027-08-20T00:00:00Z",
      Giorni: 14, Rimborso: 0, Urgente: false, Note: "Rientro previsto il 23/08.",
      Richiedente: { Id: 10, Title: "Mario Rossi", Name: USERS[0].key }, ProgettoId: 2, Progetto: { Id: 2, Title: "Portale HR" },
      Approvatori: { results: [{ Id: 11, Title: "Giulia Bianchi", Name: USERS[1].key }] },
      Sito: { Url: "https://intranet.contoso.local/hr", Description: "Policy HR" }
    });
    this.files.set(1, [{ name: "modulo-firmato.pdf", url: "#" }]);
  }
  getCurrentUser() { return delay({ id: 10, title: "Mario Rossi", login: USERS[0].key, email: USERS[0].email }); }
  getLists() { return delay(MOCK_LISTS); }
  getList(id: string) {
    const l = MOCK_LISTS.find((x) => x.id.toLowerCase() === String(id).toLowerCase());
    return delay(l ? { ...LIST, id: l.id, title: l.title } : LIST);
  }
  getItem(_l: SpListInfo, id: number) { return delay({ ...(this.items.get(id) || { Id: id }) }); }
  async saveItem(_l: SpListInfo, id: number, payload: Record<string, unknown>) {
    const itemId = id || this.nextId++;
    this.items.set(itemId, { ...(this.items.get(itemId) || {}), ...payload, Id: itemId });
    console.info("[SmartForm mock] saved item", itemId, payload);
    return delay(itemId, 400);
  }
  getAttachments(_l: SpListInfo, id: number) { return delay(this.files.get(id) || []); }
  async addAttachment(_l: SpListInfo, id: number, f: File) { this.files.set(id, [...(this.files.get(id) || []), { name: f.name, url: "#" }]); }
  async deleteAttachment(_l: SpListInfo, id: number, n: string) { this.files.set(id, (this.files.get(id) || []).filter((a) => a.name !== n)); }
  getLookupItems(_l: string, _f: string, q?: string) { return delay(PROJECTS.filter((p) => !q || p.text.toLowerCase().includes(q.toLowerCase()))); }
  searchUsers(q: string) { return delay(USERS.filter((u) => u.text.toLowerCase().includes(q.toLowerCase()))); }
  canManageList() { return delay(!/[?&]mocknoperm/i.test(window.location.search)); }
  ensureUser(login: string) { return delay((USERS.find((u) => u.key === login) || USERS[0]).id!); }
}

const LS_KEY = "smartform.mock.forms";
export class MockFormStore implements IFormStore {
  readonly kind = "mock" as const;
  private read(): Record<string, FormDocument> {
    try { return JSON.parse(localStorage.getItem(LS_KEY) || "{}"); } catch { return {}; }
  }
  private write(all: Record<string, FormDocument>) { try { localStorage.setItem(LS_KEY, JSON.stringify(all)); } catch { /* quota */ } }
  async listForms(listId?: string): Promise<StoredFormInfo[]> {
    return Object.values(this.read()).filter((d) => !listId || d.meta.listId === listId).map((d) => ({
      id: d.meta.id, name: d.meta.name || "", listId: d.meta.listId || "", listTitle: d.meta.listTitle, published: !!d.meta.published, modified: d.meta.modified
    }));
  }
  async load(id: string) { const d = this.read()[id]; if (!d) throw new Error("Form non trovata"); return normalizeDocument(d); }
  async loadPublished(listId: string) {
    const d = Object.values(this.read()).find((x) => x.meta.listId === listId && x.meta.published);
    return d ? normalizeDocument(d) : null;
  }
  async save(doc: FormDocument) {
    const all = this.read();
    const copy = { ...doc, meta: { ...doc.meta, modified: new Date().toISOString() } };
    all[copy.meta.id] = copy; this.write(all);
    return delay(copy, 300);
  }
  async publish(doc: FormDocument) {
    const all = this.read();
    Object.values(all).forEach((d) => { if (d.meta.listId === doc.meta.listId) d.meta.published = false; });
    all[doc.meta.id] = { ...doc, meta: { ...doc.meta, published: true } };
    this.write(all);
    return delay({ ok: true, message: "Form pubblicata (demo locale)." }, 300);
  }
  async unpublish(listId: string) {
    const all = this.read();
    Object.values(all).forEach((d) => { if (d.meta.listId === listId) d.meta.published = false; });
    this.write(all);
  }
}

export const MOCK_LIST_ID = LIST.id;
