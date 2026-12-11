import type { FormDocument } from "../model/schema";

/** Logical SharePoint column family (same names as SmartForm.Core SpFieldFamily). */
export type SpFamily =
  | "Text" | "Note" | "Number" | "Currency" | "DateTime" | "Boolean" | "Choice" | "MultiChoice"
  | "Lookup" | "User" | "Url" | "Calculated" | "Attachments" | "ReadOnly";

export interface SpField {
  name: string;           // InternalName
  title: string;
  family: SpFamily;
  typeAsString: string;
  required?: boolean;
  multiple?: boolean;
  choices?: string[];
  lookupList?: string;
  lookupField?: string;
  dateOnly?: boolean;     // DateTime with DisplayFormat = DateOnly
  richText?: boolean;     // Note with RichText
  description?: string;
}

export interface SpListInfo {
  id: string;
  title: string;
  hasAttachments: boolean;
  entityType?: string;    // ListItemEntityTypeFullName
  rootFolder?: string;    // server relative url
  fields: SpField[];
}

export interface LookupItem { id: number; text: string; }
export interface UserItem { id?: number; key: string; text: string; email?: string; }
export interface AttachmentInfo { name: string; url: string; }

export interface CurrentUser { id: number; title: string; login: string; email?: string; }

/** Everything the runtime and the designer need from SharePoint. */
export interface IDataService {
  readonly webUrl: string;
  getCurrentUser(): Promise<CurrentUser>;
  getLists(): Promise<{ id: string; title: string }[]>;
  getList(listId: string): Promise<SpListInfo>;
  getItem(list: SpListInfo, itemId: number): Promise<Record<string, unknown>>;
  saveItem(list: SpListInfo, itemId: number, payload: Record<string, unknown>): Promise<number>;
  getAttachments(list: SpListInfo, itemId: number): Promise<AttachmentInfo[]>;
  addAttachment(list: SpListInfo, itemId: number, file: File): Promise<void>;
  deleteAttachment(list: SpListInfo, itemId: number, name: string): Promise<void>;
  getLookupItems(listId: string, field: string, query?: string): Promise<LookupItem[]>;
  searchUsers(query: string, groups?: boolean): Promise<UserItem[]>;
  ensureUser(login: string): Promise<number>;
  /** true when the current user has "Manage Lists" on the list (designer + publish). */
  canManageList(listId: string): Promise<boolean>;
}

export interface StoredFormInfo {
  id: string;
  name: string;
  listId: string;
  listTitle?: string;
  published: boolean;
  modified?: string;
}

/** Where form designs live. */
export interface IFormStore {
  readonly kind: "ashx" | "library" | "mock";
  listForms(listId?: string): Promise<StoredFormInfo[]>;
  load(id: string): Promise<FormDocument>;
  /** Returns the published (runtime) document of a list, or null. */
  loadPublished(listId: string): Promise<FormDocument | null>;
  save(doc: FormDocument): Promise<FormDocument>;
  publish(doc: FormDocument): Promise<{ ok: boolean; message?: string; errors?: string[] }>;
  unpublish(listId: string): Promise<void>;
}
