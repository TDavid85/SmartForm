/* =========================================================================
 * SmartForm form schema ("smartform/1" design, "smartform-runtime/1" compiled).
 * The same documents are compiled server side by SmartForm.Core.JsonFormCompiler
 * (farm solution), so both runtimes read the same JSON.
 * ========================================================================= */

export type ViewName = "new" | "edit" | "display";
export const VIEWS: ViewName[] = ["new", "edit", "display"];

export type NodeKind = "field" | "control" | "container";

export type FieldType =
  | "singleText" | "multiText" | "number" | "currency" | "choice" | "boolean"
  | "date" | "dateTime" | "time" | "url" | "rating" | "lookup" | "user"
  | "attachments" | "table";

export type ControlType = "label" | "heading" | "html" | "image" | "button" | "divider";
export type ContainerType = "columns" | "tabs" | "accordion" | "wizard";
export type NodeType = FieldType | ControlType | ContainerType;

export type RuleOp = "eq" | "neq" | "contains" | "empty" | "notempty" | "gt" | "lt";
export interface RuleCondition {
  field: string;          // node key of the field the condition reads
  op: RuleOp;
  value?: string;
  logic?: "and" | "or";   // how this row combines with the previous one
}
export interface NodeRules {
  visible?: RuleCondition[];
  readonly?: RuleCondition[];
  required?: RuleCondition[];
}

export interface ChoiceOption { value: string; text: string; }

export interface FieldValidation {
  minLength?: number; maxLength?: number;
  min?: number; max?: number;
  pattern?: string; message?: string;
}

export interface NodeProps {
  // common
  showAs?: string;
  required?: boolean;
  readonly?: boolean;
  hidden?: boolean;
  placeholder?: string;
  description?: string;
  defaultValue?: unknown;
  options?: ChoiceOption[];
  multiple?: boolean;
  validation?: FieldValidation;
  css?: { class?: string; width?: string };
  js?: { onChanged?: string; onValidating?: string };
  rules?: NodeRules;
  // type specific
  mask?: string;                // singleText -> MaskedTextBox
  rows?: number;                // multiText
  decimals?: number;            // number / currency
  currency?: string;            // currency ISO code
  max?: number;                 // rating
  text?: string;                // label
  level?: number;               // heading 1..4
  source?: string;              // html
  src?: string; alt?: string;   // image
  width?: string;               // image
  caption?: string;             // button
  action?: "submit" | "cancel" | "url" | "js"; // button
  url?: string;                 // button url
  code?: string;                // button js
  spFamily?: string;            // filled by compiler / binding
  [key: string]: unknown;       // unknown keys are preserved (forward compatible)
}

export interface FieldBinding {
  field?: string;          // SP internal name
  type?: string;           // SP family, e.g. "Choice"
  list?: string;           // lookup target list id
  displayField?: string;   // lookup display field
  multiple?: boolean;
}

export interface TableColumn { name: string; title: string; type?: "text" | "number" | "date"; }
export interface ColumnSlot { span: number; children: FormNode[]; }
export interface ItemSlot { title: string; children: FormNode[]; }

export interface FormNode {
  kind: NodeKind;
  type: NodeType;
  key: string;
  title?: string;
  bind?: FieldBinding;
  props: NodeProps;
  columns?: ColumnSlot[] | TableColumn[]; // columns container OR table field columns
  items?: ItemSlot[];                     // tabs / accordion / wizard
}

export interface FormSettings {
  theme?: string;               // accent color name or #hex
  labelPosition?: "top" | "left";
  toolbar?: boolean;
  submitCaption?: string;
  cancelCaption?: string;
  afterSubmit?: "close" | "redirect" | "stay";
  redirectUrl?: string;
  css?: string;
  js?: { onReady?: string; onBeforeSubmit?: string; onSubmitted?: string };
  maxWidth?: number;
}

export interface FormMeta {
  id: string;
  name?: string;
  description?: string;
  listId?: string;
  listTitle?: string;
  webUrl?: string;
  published?: boolean;
  modified?: string;
  /** Light mode: form URLs of the list content types before publishing (restored on unpublish). */
  previousFormUrls?: Record<string, { newUrl: string; editUrl: string; displayUrl: string }>;
}

export interface FormView { root: FormNode[]; fields?: Record<string, unknown>; }

export interface FormDocument {
  schema: string;          // "smartform/1" | "smartform-runtime/1"
  meta: FormMeta;
  settings: FormSettings;
  views: Partial<Record<ViewName, FormView>>;
  compiled?: FormDocument;
}

/* ---------------------------------------------------------------- catalog */

export interface CatalogItem {
  type: NodeType;
  kind: NodeKind;
  title: string;
  icon: string;          // kendo svg icon name (resolved in the palette)
  props?: NodeProps;
  cols?: number;
}

export interface CatalogGroup { cat: string; items: CatalogItem[]; }

const opt = (n: number): ChoiceOption[] =>
  Array.from({ length: n }, (_, i) => ({ value: "Option " + (i + 1), text: "Option " + (i + 1) }));

export const CATALOG: CatalogGroup[] = [
  {
    cat: "Campi comuni",
    items: [
      { type: "singleText", kind: "field", title: "Testo", icon: "text" },
      { type: "multiText", kind: "field", title: "Testo multiriga", icon: "paragraph" },
      { type: "number", kind: "field", title: "Numero", icon: "number" },
      { type: "currency", kind: "field", title: "Valuta", icon: "currency", props: { currency: "EUR", decimals: 2 } },
      { type: "choice", kind: "field", title: "Scelta", icon: "list", props: { showAs: "dropdown", options: opt(3) } },
      { type: "boolean", kind: "field", title: "Sì/No", icon: "toggle", props: { showAs: "toggle" } },
      { type: "date", kind: "field", title: "Data", icon: "calendar" },
      { type: "dateTime", kind: "field", title: "Data e ora", icon: "datetime" },
      { type: "time", kind: "field", title: "Ora", icon: "clock" },
      { type: "url", kind: "field", title: "Collegamento", icon: "link" },
      { type: "rating", kind: "field", title: "Valutazione", icon: "star", props: { max: 5 } },
      { type: "table", kind: "field", title: "Tabella dati", icon: "table" },
      { type: "attachments", kind: "field", title: "Allegati", icon: "paperclip" }
    ]
  },
  {
    cat: "SharePoint",
    items: [
      { type: "user", kind: "field", title: "Persona o gruppo", icon: "user" },
      { type: "lookup", kind: "field", title: "Lookup", icon: "lookup" }
    ]
  },
  {
    cat: "Controlli",
    items: [
      { type: "heading", kind: "control", title: "Titolo", icon: "heading", props: { text: "Titolo sezione", level: 2 } },
      { type: "label", kind: "control", title: "Testo", icon: "label", props: { text: "Testo descrittivo" } },
      { type: "html", kind: "control", title: "HTML", icon: "html", props: { source: "<p>HTML personalizzato</p>" } },
      { type: "image", kind: "control", title: "Immagine", icon: "image", props: { src: "", alt: "" } },
      { type: "divider", kind: "control", title: "Separatore", icon: "divider" },
      { type: "button", kind: "control", title: "Pulsante", icon: "button", props: { caption: "Pulsante", action: "url" } }
    ]
  },
  {
    cat: "Contenitori",
    items: [
      { type: "columns", kind: "container", title: "Griglia 2 colonne", icon: "columns", cols: 2 },
      { type: "columns", kind: "container", title: "Griglia 3 colonne", icon: "columns3", cols: 3 },
      { type: "tabs", kind: "container", title: "Schede", icon: "tabs" },
      { type: "accordion", kind: "container", title: "Accordion", icon: "accordion" },
      { type: "wizard", kind: "container", title: "Wizard", icon: "wizard" }
    ]
  }
];

/** Default title shown for each type (used for nodes without a title). */
export function typeTitle(type: NodeType): string {
  for (const g of CATALOG) for (const i of g.items) if (i.type === type) return i.title;
  return type;
}

/* ---------------------------------------------------------------- helpers */

export const clone = <T,>(o: T): T => (o === undefined ? o : JSON.parse(JSON.stringify(o)));

export function newGuid(): string {
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    return (c === "x" ? r : (r & 0x3) | 0x8).toString(16);
  });
}

export function emptyDocument(listId?: string, listTitle?: string): FormDocument {
  return {
    schema: "smartform/1",
    meta: { id: newGuid(), name: listTitle ? listTitle + " - form" : "Nuova form", listId, listTitle, published: false },
    settings: { theme: "blue", labelPosition: "top", toolbar: true, afterSubmit: "close", submitCaption: "Salva", cancelCaption: "Annulla" },
    views: { new: { root: [] }, edit: { root: [] }, display: { root: [] } }
  };
}

/** Children lists of a node (columns container slots, tab/accordion/wizard items). */
export function childLists(n: FormNode): FormNode[][] {
  const out: FormNode[][] = [];
  if (n.kind === "container" && n.type === "columns" && n.columns)
    (n.columns as ColumnSlot[]).forEach((c) => out.push(c.children));
  if (n.items) n.items.forEach((i) => out.push(i.children));
  return out;
}

export function walk(nodes: FormNode[], fn: (n: FormNode) => void): void {
  nodes.forEach((n) => { fn(n); childLists(n).forEach((l) => walk(l, fn)); });
}

export interface NodeLocation { node: FormNode; parent: FormNode[]; index: number; }

export function findNode(nodes: FormNode[], key: string): NodeLocation | null {
  for (let i = 0; i < nodes.length; i++) {
    if (nodes[i].key === key) return { node: nodes[i], parent: nodes, index: i };
    for (const l of childLists(nodes[i])) {
      const r = findNode(l, key);
      if (r) return r;
    }
  }
  return null;
}

export function isDescendant(ancestor: FormNode, key: string): boolean {
  return childLists(ancestor).some((l) => findNode(l, key) !== null);
}

export function allFields(nodes: FormNode[]): FormNode[] {
  const out: FormNode[] = [];
  walk(nodes, (n) => { if (n.kind === "field") out.push(n); });
  return out;
}

export function newKey(doc: FormDocument, kind: NodeKind, hint?: string): string {
  const used = new Set<string>();
  Object.values(doc.views).forEach((v) => v && walk(v.root, (n) => used.add(n.key)));
  if (hint && /^[A-Za-z_][A-Za-z0-9_]{0,31}$/.test(hint) && !used.has(hint)) return hint;
  const prefix = kind === "field" ? "Field" : kind === "container" ? "Container" : "Control";
  let i = 1;
  while (used.has(prefix + i)) i++;
  return prefix + i;
}

export function makeNode(doc: FormDocument, item: CatalogItem, keyHint?: string): FormNode {
  const n: FormNode = {
    kind: item.kind, type: item.type, key: newKey(doc, item.kind, keyHint),
    title: item.title, props: clone(item.props || {})
  };
  if (item.kind === "container") {
    if (item.type === "columns") {
      const c = item.cols || 2;
      n.columns = Array.from({ length: c }, () => ({ span: Math.floor(12 / c), children: [] }));
    } else {
      const label = item.type === "wizard" ? "Passo" : item.type === "accordion" ? "Sezione" : "Scheda";
      n.items = [1, 2].map((i) => ({ title: label + " " + i, children: [] }));
    }
    delete n.title;
  }
  if (item.type === "table")
    n.columns = [{ name: "Column1", title: "Colonna 1", type: "text" }, { name: "Column2", title: "Colonna 2", type: "text" }];
  if (item.kind === "field") n.props.required = false;
  return n;
}

/** Deep clone of a node subtree with fresh keys (copy/paste, duplicate). */
export function cloneWithNewKeys(doc: FormDocument, node: FormNode): FormNode {
  const c = clone(node);
  const taken = new Set<string>();
  Object.values(doc.views).forEach((v) => v && walk(v.root, (n) => taken.add(n.key)));
  const rekey = (n: FormNode) => {
    const prefix = n.key.replace(/\d+$/, "") || "Node";
    let i = 1;
    while (taken.has(prefix + i)) i++;
    n.key = prefix + i;
    taken.add(n.key);
    childLists(n).forEach((l) => l.forEach(rekey));
  };
  rekey(c);
  return c;
}

/** Accepts design or compiled docs; always returns something renderable. */
export function normalizeDocument(input: unknown): FormDocument {
  const d = (input || {}) as Partial<FormDocument>;
  const base = emptyDocument();
  const doc: FormDocument = {
    schema: d.schema || "smartform/1",
    meta: { ...base.meta, ...(d.meta || {}) },
    settings: { ...base.settings, ...(d.settings || {}) },
    views: {},
    compiled: d.compiled
  };
  VIEWS.forEach((v) => {
    const src = d.views && d.views[v];
    doc.views[v] = { root: (src && Array.isArray(src.root) ? src.root : []) as FormNode[] };
  });
  return doc;
}
