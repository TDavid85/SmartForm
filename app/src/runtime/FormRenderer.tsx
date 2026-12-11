/* =========================================================================
 * Runtime renderer: renders a view of a SmartForm document, loads/saves the
 * SharePoint item, evaluates conditional rules and validation, runs JS hooks.
 * ========================================================================= */
import * as React from "react";
import { Button } from "@progress/kendo-react-buttons";
import { TabStrip, TabStripTab, ExpansionPanel, ExpansionPanelContent, Stepper } from "@progress/kendo-react-layout";
import { Label, Hint, Error as KError } from "@progress/kendo-react-labels";
import { Loader } from "@progress/kendo-react-indicators";
import { Notification, NotificationGroup } from "@progress/kendo-react-notification";
import { saveIcon, xIcon, chevronLeftIcon, chevronRightIcon, pencilIcon } from "@progress/kendo-svg-icons";
import {
  allFields, ColumnSlot, FormDocument, FormNode, FormSettings, ViewName, walk
} from "../model/schema";
import type { IDataService, SpListInfo, UserItem } from "../sp/types";
import { FieldWidget, safeUrl, sanitize } from "./widgets";
import {
  AttachmentsValue, defaultValue, evalRule, FormValues, fromItem, isEmpty, RuntimeCtx, safeSourceUrl, toPayload
} from "./values";
import { accentStyle } from "./theme";

export interface FormRendererProps {
  doc: FormDocument;
  mode: ViewName;
  ds: IDataService;
  listId?: string;
  itemId?: number;
  /** Designer preview: no load/save against SharePoint. */
  preview?: boolean;
  /** Called after a successful save or on cancel; default navigates per settings. */
  onClose?: (result: { saved: boolean; itemId?: number }) => void;
  onEdit?: (itemId: number) => void;
}

interface FieldState { visible: boolean; readOnly: boolean; required: boolean; }

/** Public API passed to designer-authored JavaScript (settings.js / props.js). */
export interface FormApi {
  mode: ViewName;
  itemId: number;
  values: FormValues;
  getValue(key: string): any;
  setValue(key: string, v: any): void;
  setError(key: string, msg: string): void;
  ds: IDataService;
}

function runJs(code: string | undefined, args: Record<string, unknown>): any {
  if (!code || !code.trim()) return undefined;
  try {
    // eslint-disable-next-line no-new-func
    const fn = new Function(...Object.keys(args), code);
    return fn(...Object.values(args));
  } catch (e) {
    console.error("[SmartForm] errore nello script della form:", e);
    return undefined;
  }
}

export function FormRenderer(props: FormRendererProps): JSX.Element {
  const { doc, mode, ds, preview } = props;
  const settings: FormSettings = doc.settings || {};
  const root = (doc.views[mode] && doc.views[mode]!.root) || [];
  const listId = props.listId || doc.meta.listId || "";
  const [itemId, setItemId] = React.useState(props.itemId || 0);

  const nodes = React.useMemo(() => { const m: Record<string, FormNode> = {}; walk(root, (n) => (m[n.key] = n)); return m; }, [root]);
  const fields = React.useMemo(() => allFields(root), [root]);

  const [list, setList] = React.useState<SpListInfo>();
  const [values, setValues] = React.useState<FormValues>({});
  const [errors, setErrors] = React.useState<Record<string, string>>({});
  const [loading, setLoading] = React.useState(true);
  const [saving, setSaving] = React.useState(false);
  const [toast, setToast] = React.useState<{ type: "success" | "error"; text: string } | null>(null);
  const [ctx, setCtx] = React.useState<RuntimeCtx>({ mode, userName: "", userId: 0, listId, itemId });
  const valuesRef = React.useRef(values);
  valuesRef.current = values;

  /* ------------------------------------------------ load */
  React.useEffect(() => {
    let live = true;
    (async () => {
      setLoading(true);
      try {
        const me = await ds.getCurrentUser().catch(() => ({ id: 0, title: "", login: "" }));
        const c: RuntimeCtx = { mode, userName: me.title, userId: me.id, listId, itemId };
        const meItem: UserItem = { id: me.id, key: me.login, text: me.title };
        const v: FormValues = {};
        fields.forEach((f) => (v[f.key] = defaultValue(f, c, meItem)));
        let l: SpListInfo | undefined;
        if (listId && !preview) {
          l = await ds.getList(listId);
          if (itemId > 0) {
            const item = await ds.getItem(l, itemId);
            const byName = new Map(l.fields.map((x) => [x.name, x]));
            fields.forEach((f) => {
              if (f.type === "attachments") return;
              const val = fromItem(f, byName.get(f.bind?.field || ""), item);
              if (val !== undefined) v[f.key] = val;
            });
            const att = fields.filter((f) => f.type === "attachments");
            if (att.length) {
              const files = await ds.getAttachments(l, itemId);
              att.forEach((f) => (v[f.key] = { existing: files, added: [], removed: [] }));
            }
          }
        }
        if (!live) return;
        setCtx(c); setList(l); setValues(v); setErrors({});
      } catch (e: any) {
        if (live) setToast({ type: "error", text: "Errore di caricamento: " + e.message });
      } finally {
        if (live) setLoading(false);
      }
    })();
    return () => { live = false; };
  }, [ds, listId, itemId, mode, preview, fields]);

  /* ------------------------------------------------ rules */
  const state = React.useMemo(() => {
    const out: Record<string, FieldState> = {};
    Object.values(nodes).forEach((n) => {
      const p = n.props || {};
      const r = p.rules || {};
      out[n.key] = {
        visible: !p.hidden && (!r.visible || !r.visible.length || evalRule(r.visible, values, nodes, ctx)),
        readOnly: mode === "display" || !!p.readonly || (!!r.readonly && r.readonly.length > 0 && evalRule(r.readonly, values, nodes, ctx)),
        required: mode !== "display" && (!!p.required || (!!r.required && r.required.length > 0 && evalRule(r.required, values, nodes, ctx)))
      };
    });
    return out;
  }, [nodes, values, ctx, mode]);

  /* ------------------------------------------------ API for scripts */
  const api: FormApi = React.useMemo(() => ({
    mode, itemId,
    get values() { return valuesRef.current; },
    getValue: (k: string) => valuesRef.current[k],
    setValue: (k: string, v: any) => setValues((s) => ({ ...s, [k]: v })),
    setError: (k: string, msg: string) => setErrors((s) => ({ ...s, [k]: msg })),
    ds
  }), [mode, itemId, ds]);

  React.useEffect(() => {
    if (!loading) runJs(settings.js?.onReady, { form: api });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [loading]);

  const setValue = (n: FormNode, v: any) => {
    setValues((s) => ({ ...s, [n.key]: v }));
    if (errors[n.key]) setErrors((e) => { const c = { ...e }; delete c[n.key]; return c; });
    runJs(n.props.js?.onChanged, { value: v, form: api });
  };

  /* ------------------------------------------------ validation */
  const visibleInTree = (keys: Set<string>, list: FormNode[], parentVisible: boolean) => {
    list.forEach((n) => {
      const vis = parentVisible && state[n.key]?.visible !== false;
      if (vis) keys.add(n.key);
      if (n.type === "columns" && n.columns) (n.columns as ColumnSlot[]).forEach((c) => visibleInTree(keys, c.children, vis));
      if (n.items) n.items.forEach((i) => visibleInTree(keys, i.children, vis));
    });
  };

  const validateNodes = (scope: FormNode[]): Record<string, string> => {
    const keys = new Set<string>();
    visibleInTree(keys, scope, true);
    const errs: Record<string, string> = {};
    allFields(scope).forEach((f) => {
      if (!keys.has(f.key)) return;
      const st = state[f.key];
      if (st.readOnly) return;
      const v = values[f.key];
      const val = f.props.validation || {};
      const label = f.title || f.key;
      if (st.required && isEmpty(v)) { errs[f.key] = `${label}: campo obbligatorio`; return; }
      if (isEmpty(v)) return;
      if (typeof v === "string") {
        if (val.minLength && v.length < val.minLength) errs[f.key] = val.message || `Minimo ${val.minLength} caratteri`;
        else if (val.maxLength && v.length > val.maxLength) errs[f.key] = val.message || `Massimo ${val.maxLength} caratteri`;
        else if (val.pattern) {
          try { if (!new RegExp(val.pattern).test(v)) errs[f.key] = val.message || "Formato non valido"; } catch { /* bad regex */ }
        }
      }
      if (typeof v === "number") {
        if (val.min != null && v < val.min) errs[f.key] = val.message || `Valore minimo ${val.min}`;
        if (val.max != null && v > val.max) errs[f.key] = val.message || `Valore massimo ${val.max}`;
      }
      if (f.type === "url" && v.url && !/^(https?:\/\/|\/)/i.test(v.url)) errs[f.key] = "URL non valido";
      if (!errs[f.key]) {
        const r = runJs(f.props.js?.onValidating, { value: v, form: api });
        if (r === false) errs[f.key] = val.message || "Valore non valido";
        else if (typeof r === "string" && r) errs[f.key] = r;
      }
    });
    return errs;
  };

  /* ------------------------------------------------ submit */
  const close = (saved: boolean, id?: number) => {
    if (props.onClose) return props.onClose({ saved, itemId: id });
    if (preview) return;
    const src = safeSourceUrl(new URLSearchParams(window.location.search).get("Source"));
    if (saved && settings.afterSubmit === "redirect" && settings.redirectUrl) {
      window.location.href = safeUrl(settings.redirectUrl.replace("{itemId}", String(id || "")));
    } else if (saved && settings.afterSubmit === "stay") {
      setToast({ type: "success", text: "Elemento salvato." });
    } else if (src) window.location.href = src;
    else if (list?.rootFolder) window.location.href = list.rootFolder;
    else if (window.history.length > 1) window.history.back();
  };

  const submit = async () => {
    const errs = validateNodes(root);
    setErrors(errs);
    if (Object.keys(errs).length) {
      setToast({ type: "error", text: "Correggi i campi evidenziati (" + Object.keys(errs).length + ")." });
      return;
    }
    if (runJs(settings.js?.onBeforeSubmit, { form: api }) === false) return;
    if (preview) { setToast({ type: "success", text: "Anteprima: validazione superata, nessun dato salvato." }); return; }
    if (!list) { setToast({ type: "error", text: "La form non è collegata a una lista SharePoint." }); return; }
    setSaving(true);
    try {
      const visible = new Set<string>(); visibleInTree(visible, root, true);
      const toSave = fields.filter((f) => visible.has(f.key) && !state[f.key].readOnly);
      const payload = await toPayload(toSave, list, values, ds);
      const id = await ds.saveItem(list, itemId, payload);
      for (const f of fields.filter((x) => x.type === "attachments")) {
        const a = values[f.key] as AttachmentsValue;
        if (!a) continue;
        for (const name of a.removed) await ds.deleteAttachment(list, id, name);
        for (const file of a.added) await ds.addAttachment(list, id, file);
      }
      setItemId(id);
      runJs(settings.js?.onSubmitted, { form: api, itemId: id });
      setToast({ type: "success", text: "Elemento salvato." });
      close(true, id);
    } catch (e: any) {
      setToast({ type: "error", text: "Salvataggio non riuscito: " + e.message });
    } finally { setSaving(false); }
  };

  /* ------------------------------------------------ render */
  const r: RenderCtx = { state, values, errors, setValue, ds, list, mode, validateNodes, setErrors, labelLeft: settings.labelPosition === "left", api, submit, close };

  return (
    <div className={"sf-form sf-mode-" + mode + (settings.labelPosition === "left" ? " sf-labels-left" : "")}
      style={{ ...accentStyle(settings.theme), maxWidth: settings.maxWidth || undefined }}>
      {settings.css && <style>{scopeCss(settings.css)}</style>}
      {loading ? <div className="sf-loading"><Loader type="converging-spinner" /> Caricamento...</div> : (
        <>
          {root.length === 0 && <div className="sf-empty-view">Questa vista non contiene ancora componenti.</div>}
          <NodeList nodes={root} r={r} />
          {settings.toolbar !== false && (
            <div className="sf-toolbar">
              {mode !== "display" && (
                <Button themeColor="primary" svgIcon={saveIcon} disabled={saving} onClick={submit}>
                  {saving ? "Salvataggio..." : settings.submitCaption || "Salva"}
                </Button>
              )}
              {mode === "display" && itemId > 0 && props.onEdit && (
                <Button themeColor="primary" svgIcon={pencilIcon} onClick={() => props.onEdit!(itemId)}>Modifica</Button>
              )}
              <Button svgIcon={xIcon} disabled={saving} onClick={() => close(false)}>
                {mode === "display" ? "Chiudi" : settings.cancelCaption || "Annulla"}
              </Button>
            </div>
          )}
        </>
      )}
      <NotificationGroup style={{ right: 16, bottom: 16, alignItems: "flex-end", position: "fixed", zIndex: 10000 }}>
        {toast && (
          <Notification type={{ style: toast.type, icon: true }} closable onClose={() => setToast(null)}>
            <span>{toast.text}</span>
          </Notification>
        )}
      </NotificationGroup>
    </div>
  );
}

/** Prefix every selector of the designer-authored CSS with .sf-form. */
function scopeCss(css: string): string {
  return css.replace(/(^|\})\s*([^{}@]+)\{/g, (_m, close, sel: string) =>
    close + sel.split(",").map((s) => (s.trim().startsWith(".sf-form") ? s.trim() : ".sf-form " + s.trim())).join(", ") + "{");
}

/* ---------------------------------------------------------------- node tree */

interface RenderCtx {
  state: Record<string, FieldState>;
  values: FormValues;
  errors: Record<string, string>;
  setValue: (n: FormNode, v: any) => void;
  ds: IDataService;
  list?: SpListInfo;
  mode: ViewName;
  labelLeft: boolean;
  api: FormApi;
  validateNodes: (scope: FormNode[]) => Record<string, string>;
  setErrors: React.Dispatch<React.SetStateAction<Record<string, string>>>;
  submit: () => void;
  close: (saved: boolean) => void;
}

function NodeList({ nodes, r }: { nodes: FormNode[]; r: RenderCtx }) {
  return <>{nodes.map((n) => <NodeView key={n.key} node={n} r={r} />)}</>;
}

function NodeView({ node, r }: { node: FormNode; r: RenderCtx }): JSX.Element | null {
  const st = r.state[node.key];
  if (st && !st.visible) return null;
  const cls = node.props?.css?.class || "";
  const width = node.props?.css?.width;
  const style = width ? { width } : undefined;

  if (node.kind === "field") {
    const id = "sf-" + node.key;
    const err = r.errors[node.key];
    return (
      <div className={"sf-field sf-type-" + node.type + " " + cls + (err ? " sf-invalid" : "")} style={style} data-key={node.key}>
        <Label editorId={id} className="sf-label">
          {node.title || node.key}{st?.required && <span className="sf-req" aria-hidden> *</span>}
        </Label>
        <div className="sf-control">
          <FieldWidget node={node} id={id} value={r.values[node.key]} onChange={(v) => r.setValue(node, v)}
            readOnly={!!st?.readOnly} display={r.mode === "display"} invalid={!!err} ds={r.ds} list={r.list} />
          {err ? <KError>{err}</KError> : node.props.description ? <Hint>{node.props.description}</Hint> : null}
        </div>
      </div>
    );
  }

  if (node.kind === "control") return <ControlView node={node} r={r} cls={cls} style={style} />;

  switch (node.type) {
    case "columns": {
      const cols = (node.columns || []) as ColumnSlot[];
      return (
        <div className={"sf-columns " + cls} style={style}>
          {cols.map((c, i) => (
            <div key={i} className="sf-col" style={{ flexBasis: `calc(${(100 * (c.span || 12 / cols.length)) / 12}% - 16px)` }}>
              <NodeList nodes={c.children} r={r} />
            </div>
          ))}
        </div>
      );
    }
    case "tabs": return <TabsView node={node} r={r} />;
    case "accordion": return <AccordionView node={node} r={r} />;
    case "wizard": return <WizardView node={node} r={r} />;
    default: return null;
  }
}

function ControlView({ node, r, cls, style }: { node: FormNode; r: RenderCtx; cls: string; style?: React.CSSProperties }) {
  const p = node.props;
  switch (node.type) {
    case "heading": {
      const lvl = Math.min(4, Math.max(1, Number(p.level) || 2));
      const Tag = ("h" + lvl) as "h2";
      return <Tag className={"sf-heading " + cls} style={style}>{p.text || node.title}</Tag>;
    }
    case "label": return <p className={"sf-text " + cls} style={style}>{p.text}</p>;
    case "html": return <div className={"sf-html " + cls} style={style} dangerouslySetInnerHTML={{ __html: sanitize(p.source || "") }} />;
    case "image":
      return p.src ? <img className={"sf-image " + cls} src={safeUrl(p.src)} alt={p.alt || ""} style={{ maxWidth: "100%", width: p.width || undefined, ...style }} /> : null;
    case "divider": return <hr className={"sf-divider " + cls} />;
    case "button":
      return (
        <div className={"sf-button " + cls} style={style}>
          <Button themeColor={p.action === "submit" ? "primary" : "base"} onClick={() => {
            if (p.action === "submit") r.submit();
            else if (p.action === "cancel") r.close(false);
            else if (p.action === "url" && p.url) window.open(safeUrl(p.url), "_blank", "noopener");
            else if (p.action === "js") runJs(p.code, { form: r.api });
          }}>{p.caption || node.title || "Pulsante"}</Button>
        </div>
      );
    default: return null;
  }
}

function TabsView({ node, r }: { node: FormNode; r: RenderCtx }) {
  const [sel, setSel] = React.useState(0);
  const items = node.items || [];
  return (
    <TabStrip className="sf-tabs" selected={Math.min(sel, items.length - 1)} onSelect={(e) => setSel(e.selected)} keepTabsMounted>
      {items.map((it, i) => (
        <TabStripTab key={i} title={hasError(it.children, r) ? it.title + " ⚠" : it.title}>
          <NodeList nodes={it.children} r={r} />
        </TabStripTab>
      ))}
    </TabStrip>
  );
}

function AccordionView({ node, r }: { node: FormNode; r: RenderCtx }) {
  const [open, setOpen] = React.useState<number[]>([0]);
  return (
    <div className="sf-accordion">
      {(node.items || []).map((it, i) => {
        const expanded = open.includes(i) || hasError(it.children, r);
        return (
          <ExpansionPanel key={i} title={it.title} expanded={expanded}
            onAction={() => setOpen((o) => (o.includes(i) ? o.filter((x) => x !== i) : [...o, i]))}>
            {expanded && <ExpansionPanelContent><NodeList nodes={it.children} r={r} /></ExpansionPanelContent>}
          </ExpansionPanel>
        );
      })}
    </div>
  );
}

function WizardView({ node, r }: { node: FormNode; r: RenderCtx }) {
  const [step, setStep] = React.useState(0);
  const items = node.items || [];
  const go = (to: number) => {
    if (to > step && r.mode !== "display") {
      const errs = r.validateNodes(items[step].children);
      r.setErrors((s) => ({ ...s, ...errs }));
      if (Object.keys(errs).length) return;
    }
    setStep(Math.max(0, Math.min(items.length - 1, to)));
  };
  return (
    <div className="sf-wizard">
      <Stepper value={step} items={items.map((it, i) => ({ label: it.title, isValid: hasError(it.children, r) ? false : undefined, optional: false, index: i }))}
        onChange={(e) => go(e.value)} />
      <div className="sf-wizard-body"><NodeList nodes={items[step]?.children || []} r={r} /></div>
      <div className="sf-wizard-nav">
        <Button svgIcon={chevronLeftIcon} disabled={step === 0} onClick={() => go(step - 1)}>Indietro</Button>
        <span className="sf-muted">Passo {step + 1} di {items.length}</span>
        <Button svgIcon={chevronRightIcon} disabled={step >= items.length - 1} themeColor="primary" onClick={() => go(step + 1)}>Avanti</Button>
      </div>
    </div>
  );
}

function hasError(children: FormNode[], r: RenderCtx): boolean {
  return allFields(children).some((f) => !!r.errors[f.key]);
}
