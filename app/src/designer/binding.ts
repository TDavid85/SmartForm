/* SharePoint column <-> component binding helpers used by the designer. */
import { CATALOG, CatalogItem, FieldType, FormDocument, FormNode, makeNode, typeTitle } from "../model/schema";
import type { SpFamily, SpField } from "../sp/types";

/** Which SP families each field type may bind to (first = preferred). */
export const COMPATIBLE: Record<FieldType, SpFamily[]> = {
  singleText: ["Text", "Calculated"],
  multiText: ["Note", "Text"],
  number: ["Number", "Currency"],
  currency: ["Currency", "Number"],
  choice: ["Choice", "MultiChoice", "Text"],
  boolean: ["Boolean"],
  date: ["DateTime"],
  dateTime: ["DateTime"],
  time: ["Text"],
  url: ["Url"],
  rating: ["Number"],
  lookup: ["Lookup"],
  user: ["User"],
  attachments: ["Attachments"],
  table: ["Note"]
};

export function typeForField(f: SpField): FieldType {
  switch (f.family) {
    case "Note": return "multiText";
    case "Number": return "number";
    case "Currency": return "currency";
    case "DateTime": return f.dateOnly === false ? "dateTime" : "date";
    case "Choice": case "MultiChoice": return "choice";
    case "Boolean": return "boolean";
    case "Lookup": return "lookup";
    case "User": return "user";
    case "Url": return "url";
    case "Attachments": return "attachments";
    default: return "singleText";
  }
}

function catalogItem(type: FieldType): CatalogItem {
  for (const g of CATALOG) for (const i of g.items) if (i.type === type) return i;
  return { type, kind: "field", title: typeTitle(type), icon: "text" };
}

/** Applies an SP column binding to a node (mutates). */
export function applyBinding(n: FormNode, f: SpField | null): void {
  if (!f) { delete n.bind; delete n.props.spFamily; return; }
  const defaultTitle = !n.title || n.title === typeTitle(n.type);
  n.bind = { field: f.name, type: f.family };
  n.props.spFamily = f.family;
  if (defaultTitle) n.title = f.title;
  if (f.required) n.props.required = true;
  if (f.description && !n.props.description) n.props.description = f.description;
  if (f.family === "Lookup") { n.bind.list = f.lookupList; n.bind.displayField = f.lookupField || "Title"; }
  if (f.family === "Lookup" || f.family === "User" || f.family === "MultiChoice" || f.family === "Choice") n.props.multiple = !!f.multiple;
  if (f.family === "Choice" || f.family === "MultiChoice") {
    n.props.options = (f.choices || []).map((c) => ({ value: c, text: c }));
    if (f.multiple && (!n.props.showAs || n.props.showAs === "dropdown")) n.props.showAs = "checkbox";
  }
  if (f.family === "Note" && f.richText && n.type === "multiText") n.props.showAs = "html";
  if (f.family === "Calculated") n.props.readonly = true;
}

export function nodeForField(doc: FormDocument, f: SpField): FormNode {
  const n = makeNode(doc, catalogItem(typeForField(f)), f.name);
  n.title = f.title;
  applyBinding(n, f);
  return n;
}

/** "Default form": every column, two per row, long fields full width. */
export function generateLayout(doc: FormDocument, fields: SpField[], hasAttachments: boolean): FormNode[] {
  const work: FormDocument = JSON.parse(JSON.stringify(doc));
  const out: FormNode[] = [];
  const push = (n: FormNode) => { out.push(n); work.views.new = { root: [...(work.views.new?.root || []), n] }; };
  const usable = fields.filter((f) => f.family !== "Attachments" && f.family !== "ReadOnly" && f.family !== "Calculated");
  const wide = (f: SpField) => f.family === "Note" || f.family === "MultiChoice" || (f.family === "User" && !!f.multiple);
  let pair: SpField[] = [];
  const flush = () => {
    if (!pair.length) return;
    if (pair.length === 1) push(nodeForField(work, pair[0]));
    else {
      const cols = makeNode(work, { type: "columns", kind: "container", title: "", icon: "", cols: 2 });
      // field keys default to the (unique) internal names, so no collision handling is needed here
      (cols.columns as { children: FormNode[] }[]).forEach((c, i) => c.children.push(nodeForField(work, pair[i])));
      push(cols);
    }
    pair = [];
  };
  usable.forEach((f) => {
    if (wide(f)) { flush(); push(nodeForField(work, f)); return; }
    pair.push(f);
    if (pair.length === 2) flush();
  });
  flush();
  if (hasAttachments) push(makeNode(work, catalogItem("attachments"), "Attachments"));
  return out;
}
