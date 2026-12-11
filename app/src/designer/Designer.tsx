/* =========================================================================
 * SmartForm designer: toolbar | palette | canvas | properties.
 * ========================================================================= */
import * as React from "react";
import { Button, ButtonGroup, Toolbar, ToolbarSeparator, ToolbarSpacer } from "@progress/kendo-react-buttons";
import { Dialog, DialogActionsBar } from "@progress/kendo-react-dialogs";
import { TextArea } from "@progress/kendo-react-inputs";
import { DropDownList } from "@progress/kendo-react-dropdowns";
import { Loader } from "@progress/kendo-react-indicators";
import { Notification, NotificationGroup } from "@progress/kendo-react-notification";
import {
  saveIcon, undoIcon, redoIcon, eyeIcon, codeIcon, globeIcon, monitorIcon, tabletIcon, mobileIcon,
  sparklesIcon, copyIcon, downloadIcon, uploadIcon, cancelIcon, xIcon, checkCircleIcon, exclamationCircleIcon, warningTriangleIcon, chevronLeftIcon
} from "@progress/kendo-svg-icons";
import { SvgIcon } from "@progress/kendo-react-common";
import {
  allFields, CATALOG, emptyDocument, findNode, FormDocument, FormNode, makeNode, normalizeDocument, ViewName, VIEWS, walk
} from "../model/schema";
import type { IDataService, IFormStore, SpListInfo } from "../sp/types";
import { FormRenderer } from "../runtime/FormRenderer";
import { accentStyle } from "../runtime/theme";
import { reducer, initialState, DropTarget, Device } from "./state";
import { DropList, DragPayload, CanvasCtx } from "./Canvas";
import { Palette } from "./Palette";
import { PropertiesPanel } from "./PropertiesPanel";
import { generateLayout, nodeForField } from "./binding";
import { preflight, PreflightIssue } from "./preflight";

export interface DesignerProps {
  ds: IDataService;
  store: IFormStore;
  listId: string;
  formId?: string;
  onClose?: () => void;
  /** Back to the "Form del sito" page (multi-list designer). */
  onHome?: () => void;
}

const VIEW_LABEL: Record<ViewName, string> = { new: "Nuovo", edit: "Modifica", display: "Visualizza" };
const DEVICE_W: Record<Device, number | undefined> = { desktop: undefined, tablet: 768, phone: 390 };

/** newKey/makeNode check uniqueness only inside the edited view. */
const viewDoc = (doc: FormDocument, view: ViewName): FormDocument => ({ ...doc, views: { [view]: doc.views[view] } });

export function Designer({ ds, store, listId, formId, onClose, onHome }: DesignerProps) {
  const [s, dispatch] = React.useReducer(reducer, emptyDocument(listId), initialState);
  const [list, setList] = React.useState<SpListInfo>();
  const [loading, setLoading] = React.useState(true);
  const [busy, setBusy] = React.useState<string | null>(null);
  const [toast, setToast] = React.useState<{ type: "success" | "error" | "info"; text: string; errors?: string[] } | null>(null);
  const [preview, setPreview] = React.useState(false);
  const [jsonOpen, setJsonOpen] = React.useState(false);
  const [draft, setDraft] = React.useState<FormDocument | null>(null);
  const [canManage, setCanManage] = React.useState(true);
  const [issues, setIssues] = React.useState<PreflightIssue[] | null>(null);
  const draftKey = "smartform.draft." + listId;

  /* ---------------------------------------- load */
  React.useEffect(() => {
    let live = true;
    (async () => {
      try {
        const l = listId ? await ds.getList(listId) : undefined;
        if (listId) {
          // designer and publish are for list managers only (SharePoint checks it again server side)
          const ok = await ds.canManageList(listId).catch(() => true);
          if (!ok) { if (live) setCanManage(false); return; }
        }
        let doc: FormDocument | null = null;
        if (formId) doc = await store.load(formId);
        else if (listId) {
          const forms = await store.listForms(listId).catch(() => []);
          const pick = forms.find((f) => f.published) || forms[0];
          if (pick) doc = await store.load(pick.id);
        }
        if (!doc) {
          doc = emptyDocument(l?.id || listId, l?.title);
          if (l) doc.views.new = { root: generateLayout(doc, l.fields, l.hasAttachments) };
          doc.views.edit = JSON.parse(JSON.stringify(doc.views.new));
          doc.views.display = JSON.parse(JSON.stringify(doc.views.new));
        }
        doc.meta.listId = doc.meta.listId || l?.id || listId;
        doc.meta.listTitle = l?.title || doc.meta.listTitle;
        if (!live) return;
        setList(l);
        dispatch({ type: "load", doc });
        try {
          const d = localStorage.getItem(draftKey);
          if (d) {
            const dd = normalizeDocument(JSON.parse(d));
            if ((dd.meta.modified || "") > (doc.meta.modified || "")) setDraft(dd);
          }
        } catch { /* ignore */ }
      } catch (e: any) {
        if (live) setToast({ type: "error", text: "Impossibile caricare: " + e.message });
      } finally { if (live) setLoading(false); }
    })();
    return () => { live = false; };
  }, [ds, store, listId, formId, draftKey]);

  /* ---------------------------------------- autosave draft */
  React.useEffect(() => {
    if (!s.dirty) return;
    const t = window.setTimeout(() => {
      try { localStorage.setItem(draftKey, JSON.stringify({ ...s.doc, meta: { ...s.doc.meta, modified: new Date().toISOString() } })); } catch { /* quota */ }
    }, 1500);
    return () => window.clearTimeout(t);
  }, [s.doc, s.dirty, draftKey]);

  React.useEffect(() => {
    const h = (e: BeforeUnloadEvent) => { if (s.dirty) { e.preventDefault(); e.returnValue = ""; } };
    window.addEventListener("beforeunload", h);
    return () => window.removeEventListener("beforeunload", h);
  }, [s.dirty]);

  const root = s.doc.views[s.view]?.root || [];
  const fields = list?.fields || [];
  const usedFields = React.useMemo(() => new Set(allFields(root).map((f) => f.bind?.field).filter(Boolean) as string[]), [root]);
  const selectedNode = s.selected ? findNode(root, s.selected)?.node || null : null;

  const parentOf = React.useCallback((key: string): string | null => {
    let found: string | null = null;
    walk(root, (n) => {
      const lists: FormNode[][] = [];
      if (n.type === "columns" && n.columns) (n.columns as any[]).forEach((c) => lists.push(c.children));
      (n.items || []).forEach((i) => lists.push(i.children));
      if (lists.some((l) => l.some((c) => c.key === key))) found = n.key;
    });
    return found;
  }, [root]);

  /* ---------------------------------------- drop / add */
  const buildNode = (p: DragPayload): FormNode | null => {
    const vd = viewDoc(s.doc, s.view);
    if (p.from === "palette") return makeNode(vd, CATALOG[p.index[0]].items[p.index[1]]);
    if (p.from === "spfield") {
      const f = fields.find((x) => x.name === p.name);
      if (!f) return null;
      if (usedFields.has(f.name)) setToast({ type: "info", text: `La colonna "${f.title}" è già presente in questa vista.` });
      return nodeForField(vd, f);
    }
    return null;
  };

  const onDrop = (p: DragPayload, t: DropTarget) => {
    if (p.from === "node") { dispatch({ type: "move", key: p.key, target: t }); return; }
    const n = buildNode(p);
    if (n) dispatch({ type: "insert", node: n, target: t });
  };

  /** Double click in the palette: insert after the selection (or at the end). */
  const onAdd = (p: DragPayload) => {
    const n = buildNode(p);
    if (!n) return;
    let target: DropTarget = { parentKey: null, slot: 0, index: root.length };
    if (s.selected) {
      const loc = findNode(root, s.selected);
      if (loc && loc.node.kind === "container" && (loc.node.type === "columns" || loc.node.items)) {
        target = { parentKey: loc.node.key, slot: 0, index: 9999 };
      } else if (loc) {
        target = { parentKey: parentOf(s.selected), slot: slotOf(loc.parent), index: loc.index + 1 };
      }
    }
    dispatch({ type: "insert", node: n, target });
    setTimeout(() => document.querySelector(`[data-key="${n.key}"]`)?.scrollIntoView({ block: "nearest", behavior: "smooth" }), 50);
  };

  const slotOf = (parentList: FormNode[]): number => {
    let slot = 0;
    walk(root, (n) => {
      if (n.type === "columns" && n.columns) (n.columns as any[]).forEach((c, i) => { if (c.children === parentList) slot = i; });
      (n.items || []).forEach((it, i) => { if (it.children === parentList) slot = i; });
    });
    return slot;
  };

  /* ---------------------------------------- save / publish */
  const save = async (): Promise<FormDocument | null> => {
    setBusy("save");
    try {
      const saved = await store.save(s.doc);
      dispatch({ type: "saved", doc: saved });
      try { localStorage.removeItem(draftKey); } catch { /* ignore */ }
      setToast({ type: "success", text: "Form salvata." });
      return saved;
    } catch (e: any) {
      setToast({ type: "error", text: "Salvataggio non riuscito: " + e.message });
      return null;
    } finally { setBusy(null); }
  };

  /** Pre-flight check: errors block publishing, warnings ask for confirmation. */
  const publish = async (force = false) => {
    const found = preflight(s.doc, list);
    if (!force && found.length) { setIssues(found); return; }
    setIssues(null);
    const saved = await save();
    if (!saved) return;
    setBusy("publish");
    try {
      const r = await store.publish({ ...s.doc, meta: { ...s.doc.meta, ...saved.meta } });
      if (r.ok) { dispatch({ type: "meta", patch: { published: true } }); dispatch({ type: "saved" }); }
      setToast(r.ok
        ? { type: "success", text: r.message || "Form pubblicata: New/Edit/Display della lista ora usano questa form." }
        : { type: "error", text: r.message || "Pubblicazione non riuscita.", errors: r.errors });
    } finally { setBusy(null); }
  };

  const goTo = (i: PreflightIssue) => {
    setIssues(null);
    if (i.view !== s.view) dispatch({ type: "view", view: i.view });
    if (i.key) setTimeout(() => {
      dispatch({ type: "select", key: i.key! });
      document.querySelector(`[data-key="${i.key}"]`)?.scrollIntoView({ block: "center", behavior: "smooth" });
    }, 0);
  };

  /* one-shot notices from the reducer (e.g. rule conditions removed) */
  React.useEffect(() => {
    if (s.notice) setToast({ type: "info", text: s.notice.text });
  }, [s.notice]);

  const unpublish = async () => {
    setBusy("publish");
    try {
      await store.unpublish(s.doc.meta.listId || listId);
      dispatch({ type: "meta", patch: { published: false } }); dispatch({ type: "saved" });
      setToast({ type: "success", text: "Ripristinate le form standard di SharePoint." });
    } catch (e: any) { setToast({ type: "error", text: e.message }); } finally { setBusy(null); }
  };

  /* ---------------------------------------- keyboard */
  React.useEffect(() => {
    const h = (e: KeyboardEvent) => {
      const t = e.target as HTMLElement;
      const typing = /INPUT|TEXTAREA|SELECT/.test(t.tagName) || t.isContentEditable;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") { e.preventDefault(); save(); return; }
      if (typing) return;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") { e.preventDefault(); dispatch({ type: e.shiftKey ? "redo" : "undo" }); }
      else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "y") { e.preventDefault(); dispatch({ type: "redo" }); }
      else if ((e.key === "Delete" || e.key === "Backspace") && s.selected) { e.preventDefault(); dispatch({ type: "remove", key: s.selected }); }
      else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "d" && s.selected) { e.preventDefault(); dispatch({ type: "duplicate", key: s.selected }); }
      else if (e.key === "Escape") dispatch({ type: "select", key: null });
    };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  });

  const ctx: CanvasCtx = { selected: s.selected, dispatch, onDrop, ds, parentOf };
  const count = (v: ViewName) => allFields(s.doc.views[v]?.root || []).length;

  if (loading) return <div className="sf-designer sf-center"><Loader size="large" type="converging-spinner" /><p>Caricamento del designer...</p></div>;
  if (!canManage) return (
    <div className="sf-designer sf-center">
      <h3>Accesso negato</h3>
      <p>Per modificare le form di questa lista serve l'autorizzazione «Gestione elenchi» (proprietario del sito o della lista).</p>
    </div>
  );

  return (
    <div className="sf-designer" style={accentStyle(s.doc.settings.theme)}>
      <Toolbar className="sf-topbar">
        {onHome && <Button svgIcon={chevronLeftIcon} fillMode="flat" title="Tutte le liste"
          onClick={() => (!s.dirty || window.confirm("Ci sono modifiche non salvate. Tornare all'elenco delle liste?")) && onHome()} />}
        <div className="sf-brand"><span className="sf-logo">F</span><div><strong>{s.doc.meta.name || "Form"}</strong>
          <small>{s.doc.meta.published ? <span className="sf-pub">● Pubblicata</span> : "Non pubblicata"}{s.dirty && " · non salvato"} · {list ? list.title : "nessuna lista"}</small></div></div>
        <ToolbarSeparator />
        <ButtonGroup>
          {VIEWS.map((v) => (
            <Button key={v} togglable selected={s.view === v} onClick={() => dispatch({ type: "view", view: v })}>
              {VIEW_LABEL[v]}<span className="sf-count">{count(v)}</span>
            </Button>
          ))}
        </ButtonGroup>
        <CopyView view={s.view} onCopy={(from) => dispatch({ type: "copyView", from })} />
        <ToolbarSeparator />
        <ButtonGroup>
          <Button svgIcon={monitorIcon} togglable selected={s.device === "desktop"} title="Desktop" onClick={() => dispatch({ type: "device", device: "desktop" })} />
          <Button svgIcon={tabletIcon} togglable selected={s.device === "tablet"} title="Tablet" onClick={() => dispatch({ type: "device", device: "tablet" })} />
          <Button svgIcon={mobileIcon} togglable selected={s.device === "phone"} title="Smartphone" onClick={() => dispatch({ type: "device", device: "phone" })} />
        </ButtonGroup>
        <ToolbarSeparator />
        <Button svgIcon={undoIcon} fillMode="flat" title="Annulla (Ctrl+Z)" disabled={!s.undo.length} onClick={() => dispatch({ type: "undo" })} />
        <Button svgIcon={redoIcon} fillMode="flat" title="Ripeti (Ctrl+Y)" disabled={!s.redo.length} onClick={() => dispatch({ type: "redo" })} />
        <ToolbarSpacer />
        <Button svgIcon={codeIcon} fillMode="flat" onClick={() => setJsonOpen(true)}>JSON</Button>
        <Button svgIcon={eyeIcon} fillMode="outline" onClick={() => setPreview(true)}>Anteprima</Button>
        <Button svgIcon={saveIcon} disabled={!!busy} onClick={save}>{busy === "save" ? "Salvataggio..." : "Salva"}</Button>
        <Button svgIcon={checkCircleIcon} fillMode="flat" title="Controlla la form prima di pubblicarla" onClick={() => { const f = preflight(s.doc, list); setIssues(f); }}>Verifica</Button>
        <Button svgIcon={globeIcon} themeColor="primary" disabled={!!busy || !list} onClick={() => publish()}>{busy === "publish" ? "Pubblicazione..." : "Salva e pubblica"}</Button>
        {s.doc.meta.published && <Button svgIcon={cancelIcon} fillMode="flat" title="Ripristina le form standard" disabled={!!busy} onClick={unpublish} />}
        {onClose && <Button svgIcon={xIcon} fillMode="flat" title="Chiudi" onClick={() => (!s.dirty || window.confirm("Ci sono modifiche non salvate. Chiudere comunque?")) && onClose()} />}
      </Toolbar>

      {draft && (
        <div className="sf-banner">
          È presente una bozza locale più recente ({new Date(draft.meta.modified || "").toLocaleString()}).
          <Button size="small" themeColor="primary" onClick={() => { dispatch({ type: "load", doc: draft }); setDraft(null); }}>Ripristina bozza</Button>
          <Button size="small" fillMode="flat" onClick={() => { localStorage.removeItem(draftKey); setDraft(null); }}>Ignora</Button>
        </div>
      )}

      <div className="sf-main">
        <Palette fields={fields} usedFields={usedFields} onAdd={onAdd} listTitle={list?.title} />

        <main className="sf-canvas-wrap" onClick={() => dispatch({ type: "select", key: null })}>
          <div className={"sf-canvas sf-device-" + s.device} style={{ maxWidth: DEVICE_W[s.device] || s.doc.settings.maxWidth || undefined }}>
            <div className={"sf-form sf-design" + (s.doc.settings.labelPosition === "left" && s.device !== "phone" ? " sf-labels-left" : "")}>
              {root.length === 0 && (
                <div className="sf-empty-canvas">
                  <h3>La vista «{VIEW_LABEL[s.view]}» è vuota</h3>
                  <p>Trascina componenti o colonne dalla barra a sinistra, oppure</p>
                  <div className="sf-empty-actions">
                    {list && <Button svgIcon={sparklesIcon} themeColor="primary" onClick={(e) => { e.stopPropagation(); dispatch({ type: "replaceView", nodes: generateLayout(viewDoc(s.doc, s.view), list.fields, list.hasAttachments) }); }}>Genera dalle colonne della lista</Button>}
                    {VIEWS.filter((v) => v !== s.view && count(v) > 0).map((v) => (
                      <Button key={v} svgIcon={copyIcon} onClick={(e) => { e.stopPropagation(); dispatch({ type: "copyView", from: v }); }}>Copia da «{VIEW_LABEL[v]}»</Button>
                    ))}
                  </div>
                </div>
              )}
              <DropList nodes={root} parentKey={null} slot={0} ctx={ctx} />
              {s.doc.settings.toolbar !== false && (
                <div className="sf-toolbar sf-inert">
                  {s.view !== "display" && <Button themeColor="primary" svgIcon={saveIcon}>{s.doc.settings.submitCaption || "Salva"}</Button>}
                  <Button>{s.view === "display" ? "Chiudi" : s.doc.settings.cancelCaption || "Annulla"}</Button>
                </div>
              )}
            </div>
          </div>
        </main>

        <PropertiesPanel doc={s.doc} view={s.view} node={selectedNode} fields={fields} dispatch={dispatch} />
      </div>

      {preview && (
        <Dialog title={`Anteprima · ${VIEW_LABEL[s.view]}`} onClose={() => setPreview(false)} width={Math.min(window.innerWidth - 40, DEVICE_W[s.device] ? DEVICE_W[s.device]! + 64 : 1100)} height="90vh" className="sf-preview-dialog">
          <FormRenderer doc={s.doc} mode={s.view} ds={ds} preview onClose={() => setPreview(false)} />
        </Dialog>
      )}

      {issues && <PreflightDialog issues={issues} busy={!!busy} onClose={() => setIssues(null)} onGo={goTo} onPublish={() => publish(true)} />}

      {jsonOpen && <JsonDialog doc={s.doc} onClose={() => setJsonOpen(false)} onApply={(d) => { dispatch({ type: "load", doc: { ...d, meta: { ...d.meta, listId: s.doc.meta.listId, listTitle: s.doc.meta.listTitle } } }); setJsonOpen(false); setToast({ type: "info", text: "JSON applicato. Ricorda di salvare." }); }} />}

      <NotificationGroup style={{ right: 16, bottom: 16, alignItems: "flex-end", position: "fixed", zIndex: 10003 }}>
        {toast && (
          <Notification type={{ style: toast.type, icon: true }} closable onClose={() => setToast(null)}>
            <div>{toast.text}</div>
            {toast.errors && <ul className="sf-errlist">{toast.errors.slice(0, 8).map((e, i) => <li key={i}>{e}</li>)}</ul>}
          </Notification>
        )}
      </NotificationGroup>
    </div>
  );
}

function CopyView({ view, onCopy }: { view: ViewName; onCopy: (from: ViewName) => void }) {
  const data = VIEWS.filter((v) => v !== view).map((v) => ({ value: v, text: "Copia layout da «" + VIEW_LABEL[v] + "»" }));
  return (
    <DropDownList data={data} textField="text" dataItemKey="value" value={null} defaultItem={{ value: "", text: "Copia da..." }} style={{ width: 150 }}
      onChange={(e) => { if (e.value?.value && window.confirm(`Sostituire la vista «${VIEW_LABEL[view]}» con «${VIEW_LABEL[e.value.value as ViewName]}»?`)) onCopy(e.value.value); }} />
  );
}

function JsonDialog({ doc, onClose, onApply }: { doc: FormDocument; onClose: () => void; onApply: (d: FormDocument) => void }) {
  const [text, setText] = React.useState(() => JSON.stringify({ ...doc, compiled: undefined }, null, 2));
  const [err, setErr] = React.useState("");
  const file = React.useRef<HTMLInputElement>(null);
  const apply = () => {
    try {
      const j = JSON.parse(text);
      if (!j.views) throw new Error("Manca la proprietà views");
      onApply(normalizeDocument(j));
    } catch (e: any) { setErr(e.message); }
  };
  const download = () => {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([text], { type: "application/json" }));
    a.download = (doc.meta.name || "form").replace(/[^\w\- ]+/g, "") + ".json";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  };
  return (
    <Dialog title="Definizione JSON (smartform/1)" onClose={onClose} width={Math.min(window.innerWidth - 40, 900)}>
      <TextArea value={text} rows={22} className="sf-mono" onChange={(e) => { setText(String(e.value)); setErr(""); }} />
      {err && <div className="k-form-error">{err}</div>}
      <input ref={file} type="file" accept=".json,application/json" hidden onChange={async (e) => {
        const f = e.target.files?.[0]; if (f) setText(await f.text()); e.target.value = "";
      }} />
      <DialogActionsBar layout="end">
        <Button svgIcon={uploadIcon} onClick={() => file.current?.click()}>Importa file</Button>
        <Button svgIcon={downloadIcon} onClick={download}>Esporta</Button>
        <Button onClick={onClose}>Annulla</Button>
        <Button themeColor="primary" onClick={apply}>Applica</Button>
      </DialogActionsBar>
    </Dialog>
  );
}

function PreflightDialog({ issues, busy, onClose, onGo, onPublish }: {
  issues: PreflightIssue[]; busy: boolean; onClose: () => void; onGo: (i: PreflightIssue) => void; onPublish: () => void;
}) {
  const errors = issues.filter((i) => i.level === "error");
  const warnings = issues.filter((i) => i.level === "warning");
  const row = (i: PreflightIssue, n: number) => (
    <li key={n} className={"sf-pf-item sf-pf-" + i.level}>
      <SvgIcon icon={i.level === "error" ? exclamationCircleIcon : warningTriangleIcon} />
      <span>{i.message}</span>
      <Button size="small" fillMode="flat" themeColor="primary" onClick={() => onGo(i)}>Vai a</Button>
    </li>
  );
  return (
    <Dialog title="Verifica della form" onClose={onClose} width={Math.min(window.innerWidth - 40, 720)}>
      {!issues.length && <p className="sf-pf-ok"><SvgIcon icon={checkCircleIcon} /> Nessun problema trovato: la form è pronta per la pubblicazione.</p>}
      {errors.length > 0 && <>
        <h4 className="sf-pf-title">Errori da correggere ({errors.length})</h4>
        <ul className="sf-pf-list">{errors.map(row)}</ul>
      </>}
      {warnings.length > 0 && <>
        <h4 className="sf-pf-title">Avvisi ({warnings.length})</h4>
        <ul className="sf-pf-list">{warnings.map(row)}</ul>
      </>}
      <DialogActionsBar layout="end">
        <Button onClick={onClose}>Chiudi</Button>
        <Button themeColor="primary" disabled={busy || errors.length > 0} title={errors.length ? "Correggi prima gli errori" : undefined} onClick={onPublish}>
          {warnings.length ? "Pubblica comunque" : "Pubblica"}
        </Button>
      </DialogActionsBar>
    </Dialog>
  );
}
