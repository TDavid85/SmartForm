/* Designer state: reducer with undo/redo over the design document. */
import { cleanupRules } from "./preflight";
import {
  clone, cloneWithNewKeys, ColumnSlot, FormDocument, FormMeta, FormNode, FormSettings,
  findNode, isDescendant, ViewName
} from "../model/schema";

export type Device = "desktop" | "tablet" | "phone";

/** Where to drop: list = root (parentKey null) or the slot-th child list of a container. */
export interface DropTarget { parentKey: string | null; slot: number; index: number; }

export interface DesignerState {
  doc: FormDocument;
  view: ViewName;
  selected: string | null;
  device: Device;
  undo: string[];
  redo: string[];
  dirty: boolean;
  lastEdit?: { key: string; t: number };
  /** One-shot message for the UI (e.g. rule conditions removed automatically). */
  notice?: { text: string; id: number };
}

export type Action =
  | { type: "load"; doc: FormDocument }
  | { type: "view"; view: ViewName }
  | { type: "select"; key: string | null }
  | { type: "device"; device: Device }
  | { type: "insert"; node: FormNode; target: DropTarget }
  | { type: "move"; key: string; target: DropTarget }
  | { type: "remove"; key: string }
  | { type: "duplicate"; key: string }
  | { type: "shift"; key: string; delta: number }
  | { type: "updateNode"; key: string; fn: (n: FormNode) => void }
  | { type: "settings"; patch: Partial<FormSettings> }
  | { type: "meta"; patch: Partial<FormMeta> }
  | { type: "replaceView"; nodes: FormNode[] }
  | { type: "copyView"; from: ViewName }
  | { type: "undo" } | { type: "redo" } | { type: "saved"; doc?: FormDocument };

export function initialState(doc: FormDocument): DesignerState {
  return { doc, view: "new", selected: null, device: "desktop", undo: [], redo: [], dirty: false };
}

function rootOf(doc: FormDocument, view: ViewName): FormNode[] {
  if (!doc.views[view]) doc.views[view] = { root: [] };
  return doc.views[view]!.root;
}

/** Resolves the target list inside (mutable) doc. */
export function targetList(doc: FormDocument, view: ViewName, t: DropTarget): FormNode[] | null {
  const root = rootOf(doc, view);
  if (!t.parentKey) return root;
  const loc = findNode(root, t.parentKey);
  if (!loc) return null;
  const n = loc.node;
  if (n.type === "columns" && n.columns) return ((n.columns as ColumnSlot[])[t.slot] || null)?.children ?? null;
  if (n.items) return n.items[t.slot]?.children ?? null;
  return null;
}

function mutate(s: DesignerState, fn: (doc: FormDocument) => string | null | void, coalesceKey?: string): DesignerState {
  const now = Date.now();
  // typing in the property panel produces one undo step per field, not per keystroke
  const coalesce = !!coalesceKey && !!s.lastEdit && s.lastEdit.key === coalesceKey && now - s.lastEdit.t < 1200;
  const before = coalesce ? null : JSON.stringify(s.doc);
  const doc = clone(s.doc);
  const sel = fn(doc);
  return {
    ...s, doc, dirty: true, undo: before ? [...s.undo.slice(-79), before] : s.undo, redo: [],
    selected: sel === undefined ? s.selected : sel,
    lastEdit: coalesceKey ? { key: coalesceKey, t: now } : undefined
  };
}

/** After a structural change: drop rule conditions that point to removed fields/options. */
function withCleanup(s: DesignerState): DesignerState {
  const root = s.doc.views[s.view]?.root;
  if (!root) return s;
  const n = cleanupRules(root); // s.doc is already a fresh clone made by mutate()
  if (!n) return s;
  return { ...s, notice: { id: Date.now(), text: n === 1
    ? "1 condizione di regola non più valida è stata rimossa."
    : `${n} condizioni di regola non più valide sono state rimosse.` } };
}

export function reducer(s: DesignerState, a: Action): DesignerState {
  switch (a.type) {
    case "load": return initialState(a.doc);
    case "view": return { ...s, view: a.view, selected: null };
    case "select": return { ...s, selected: a.key };
    case "device": return { ...s, device: a.device };
    case "saved": return { ...s, dirty: false, doc: a.doc ? { ...s.doc, meta: { ...s.doc.meta, ...a.doc.meta } } : s.doc };

    case "insert":
      return mutate(s, (doc) => {
        const list = targetList(doc, s.view, a.target);
        if (!list) return null;
        list.splice(Math.min(a.target.index, list.length), 0, a.node);
        return a.node.key;
      });

    case "move":
      return mutate(s, (doc) => {
        const root = rootOf(doc, s.view);
        const loc = findNode(root, a.key);
        if (!loc) return null;
        if (a.target.parentKey === a.key || (a.target.parentKey && isDescendant(loc.node, a.target.parentKey))) return a.key;
        const dest = targetList(doc, s.view, a.target);
        if (!dest) return a.key;
        let idx = a.target.index;
        if (dest === loc.parent && loc.index < idx) idx--; // removing shifts following items
        loc.parent.splice(loc.index, 1);
        dest.splice(Math.min(idx, dest.length), 0, loc.node);
        return a.key;
      });

    case "remove":
      return withCleanup(mutate(s, (doc) => {
        const loc = findNode(rootOf(doc, s.view), a.key);
        if (loc) loc.parent.splice(loc.index, 1);
        return null;
      }));

    case "duplicate":
      return mutate(s, (doc) => {
        const loc = findNode(rootOf(doc, s.view), a.key);
        if (!loc) return null;
        const c = cloneWithNewKeys(doc, loc.node);
        if (c.title && loc.node.kind === "field") c.title = loc.node.title + " (copia)";
        loc.parent.splice(loc.index + 1, 0, c);
        return c.key;
      });

    case "shift":
      return mutate(s, (doc) => {
        const loc = findNode(rootOf(doc, s.view), a.key);
        if (!loc) return null;
        const to = loc.index + a.delta;
        if (to < 0 || to >= loc.parent.length) return a.key;
        const [n] = loc.parent.splice(loc.index, 1);
        loc.parent.splice(to, 0, n);
        return a.key;
      });

    case "updateNode":
      return withCleanup(mutate(s, (doc) => {
        const loc = findNode(rootOf(doc, s.view), a.key);
        if (loc) a.fn(loc.node);
        return loc ? loc.node.key : null;
      }, "node:" + a.key));

    case "settings": return mutate(s, (doc) => { doc.settings = { ...doc.settings, ...a.patch }; }, "settings");
    case "meta": return mutate(s, (doc) => { doc.meta = { ...doc.meta, ...a.patch }; }, "meta");
    case "replaceView": return mutate(s, (doc) => { doc.views[s.view] = { root: a.nodes }; return null; });
    case "copyView": return mutate(s, (doc) => { doc.views[s.view] = { root: clone(rootOf(doc, a.from)) }; return null; });

    case "undo": {
      if (!s.undo.length) return s;
      const prev = s.undo[s.undo.length - 1];
      return { ...s, doc: JSON.parse(prev), undo: s.undo.slice(0, -1), redo: [...s.redo, JSON.stringify(s.doc)], dirty: true };
    }
    case "redo": {
      if (!s.redo.length) return s;
      const next = s.redo[s.redo.length - 1];
      return { ...s, doc: JSON.parse(next), redo: s.redo.slice(0, -1), undo: [...s.undo, JSON.stringify(s.doc)], dirty: true };
    }
  }
}
