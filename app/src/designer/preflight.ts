/* =========================================================================
 * Pre-flight check (idea from SharePoint Smart Forms, MIT, Sean Regan):
 * finds problems before publishing, each with a "Vai a" target.
 * Also: automatic cleanup of rule conditions that no longer make sense.
 * ========================================================================= */
import {
  allFields, ColumnSlot, FieldType, FormDocument, FormNode, RuleCondition, typeTitle, ViewName, VIEWS, walk
} from "../model/schema";
import type { SpListInfo } from "../sp/types";
import { COMPATIBLE } from "./binding";

export interface PreflightIssue {
  level: "error" | "warning";
  view: ViewName;
  key?: string;          // node to select with "Vai a"
  message: string;
}

const VIEW_LABEL: Record<ViewName, string> = { new: "Nuovo", edit: "Modifica", display: "Visualizza" };
const KEY_RX = /^[A-Za-z_][A-Za-z0-9_]{0,31}$/;
const RULE_KINDS = ["visible", "readonly", "required"] as const;
const RULE_LABEL: Record<(typeof RULE_KINDS)[number], string> = { visible: "Visibile quando", readonly: "Sola lettura quando", required: "Obbligatorio quando" };

const label = (n: FormNode) => `«${n.title || n.key}»`;

export function preflight(doc: FormDocument, list?: SpListInfo): PreflightIssue[] {
  const out: PreflightIssue[] = [];
  const cols = new Map((list?.fields || []).map((f) => [f.name, f]));

  VIEWS.forEach((view) => {
    const root = doc.views[view]?.root || [];
    const add = (level: PreflightIssue["level"], message: string, key?: string) =>
      out.push({ level, view, key, message: `[${VIEW_LABEL[view]}] ${message}` });

    if (!root.length) { add("warning", "La vista è vuota: verrà mostrata una form senza campi."); return; }

    const all: FormNode[] = [];
    walk(root, (n) => all.push(n));
    const fields = allFields(root);
    const keys = new Map<string, number>();
    all.forEach((n) => keys.set(n.key, (keys.get(n.key) || 0) + 1));
    const byKey = new Map(fields.map((f) => [f.key, f]));
    const bound = new Map<string, FormNode[]>();

    all.forEach((n) => {
      if (!KEY_RX.test(n.key)) add("error", `Nome interno "${n.key}" non valido (solo lettere, numeri e _).`, n.key);
      if ((keys.get(n.key) || 0) > 1) add("error", `Nome interno "${n.key}" usato più volte.`, n.key);

      // containers
      if (n.kind === "container") {
        if (n.type === "columns" && !((n.columns || []) as ColumnSlot[]).some((c) => c.children.length))
          add("warning", "Griglia senza componenti.", n.key);
        if (n.items && !n.items.some((i) => i.children.length)) add("warning", `${typeTitle(n.type)} senza componenti.`, n.key);
      }
      if (n.type === "image" && !n.props.src) add("warning", "Immagine senza URL.", n.key);
      if (n.type === "button" && n.props.action === "url" && !n.props.url) add("warning", `Pulsante ${label(n)} senza URL.`, n.key);

      // rules
      const r = n.props.rules;
      if (r) RULE_KINDS.forEach((k) => (r[k] || []).forEach((c) => {
        if (!c.field) add("error", `${label(n)}: condizione "${RULE_LABEL[k]}" senza campo.`, n.key);
        else if (!byKey.has(c.field)) add("error", `${label(n)}: la condizione "${RULE_LABEL[k]}" usa il campo "${c.field}" che non esiste in questa vista.`, n.key);
        else if (c.op !== "empty" && c.op !== "notempty" && (c.value === undefined || c.value === ""))
          add("warning", `${label(n)}: condizione "${RULE_LABEL[k]}" con valore vuoto.`, n.key);
      }));
    });

    fields.forEach((f) => {
      const p = f.props;
      if (f.type === "choice" && !(p.options || []).length) add("error", `${label(f)}: campo Scelta senza opzioni.`, f.key);
      if (f.type === "lookup" && !f.bind?.list) add("error", `${label(f)}: Lookup senza lista di origine.`, f.key);
      if (p.validation?.pattern) {
        try { new RegExp(p.validation.pattern); } catch { add("error", `${label(f)}: espressione regolare non valida.`, f.key); }
      }
      if (f.type === "attachments") {
        if (list && !list.hasAttachments) add("warning", `${label(f)}: gli allegati sono disattivati nella lista.`, f.key);
        return;
      }
      const name = f.bind?.field;
      if (!name) {
        if (view !== "display") add("warning", `${label(f)}: non collegato a nessuna colonna, il valore non verrà salvato.`, f.key);
        return;
      }
      if (list) {
        const col = cols.get(name);
        if (!col) { add("error", `${label(f)}: la colonna "${name}" non esiste più nella lista.`, f.key); return; }
        const fams = COMPATIBLE[f.type as FieldType] || [];
        if (!fams.includes(col.family)) add("error", `${label(f)}: la colonna "${col.title}" (${col.typeAsString}) non è compatibile con ${typeTitle(f.type)}.`, f.key);
        if (col.family === "Calculated" && !p.readonly && view !== "display")
          add("error", `${label(f)}: la colonna calcolata "${col.title}" è in sola lettura; imposta il campo come Sola lettura.`, f.key);
      }
      bound.set(name, [...(bound.get(name) || []), f]);
    });

    bound.forEach((nodes, name) => {
      if (nodes.length > 1) add("error", `La colonna "${name}" è collegata ${nodes.length} volte (${nodes.map((x) => x.key).join(", ")}).`, nodes[1].key);
    });

    if (list && view !== "display") {
      list.fields.filter((c) => c.required && !bound.has(c.name) && c.family !== "Calculated").forEach((c) =>
        add("warning", `La colonna obbligatoria "${c.title}" non è nella form: SharePoint potrebbe rifiutare il salvataggio.`));
    }
  });
  return out;
}

/* ------------------------------------------------------------ rule cleanup */

/** Removes conditions that point to deleted fields or to option values that no longer exist.
 *  Rows still being edited (empty field or empty value) are kept. Returns how many were removed. */
export function cleanupRules(root: FormNode[]): number {
  const fields = new Map(allFields(root).map((f) => [f.key, f]));
  let removed = 0;
  const valid = (c: RuleCondition): boolean => {
    if (!c.field) return true;
    const f = fields.get(c.field);
    if (!f) return false;
    if (c.op === "empty" || c.op === "notempty" || c.value === undefined || c.value === "") return true;
    if (/\{.+\}/.test(c.value)) return true; // tokens are resolved at runtime
    if (f.type === "choice" && (c.op === "eq" || c.op === "neq" || c.op === "contains") && (f.props.options || []).length)
      return (f.props.options || []).some((o) => o.value === c.value);
    if (f.type === "boolean") return c.value === "true" || c.value === "false";
    return true;
  };
  walk(root, (n) => {
    const r = n.props.rules;
    if (!r) return;
    RULE_KINDS.forEach((k) => {
      const list = r[k];
      if (!list) return;
      const kept = list.filter(valid);
      removed += list.length - kept.length;
      if (kept.length) r[k] = kept; else delete r[k];
    });
    if (!Object.keys(r).length) delete n.props.rules;
  });
  return removed;
}
