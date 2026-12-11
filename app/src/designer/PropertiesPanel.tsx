/* Right-hand property panel: node properties, conditional rules, scripts, form settings. */
import * as React from "react";
import { Input, TextArea, NumericTextBox, Switch, Checkbox } from "@progress/kendo-react-inputs";
import { DropDownList } from "@progress/kendo-react-dropdowns";
import { Button } from "@progress/kendo-react-buttons";
import { TabStrip, TabStripTab } from "@progress/kendo-react-layout";
import { Label, Hint } from "@progress/kendo-react-labels";
import { plusIcon, trashIcon, arrowUpIcon, arrowDownIcon } from "@progress/kendo-svg-icons";
import {
  allFields, ColumnSlot, FieldType, FormDocument, FormNode, NodeRules, RuleCondition, RuleOp, TableColumn, typeTitle, ViewName
} from "../model/schema";
import type { SpField } from "../sp/types";
import type { Action } from "./state";
import { applyBinding, COMPATIBLE } from "./binding";
import { THEMES } from "../runtime/theme";

interface Props {
  doc: FormDocument;
  view: ViewName;
  node: FormNode | null;
  fields: SpField[];
  dispatch: React.Dispatch<Action>;
}

/* ------------------------------------------------ small form helpers */

const Row = ({ label, hint, children }: { label: string; hint?: string; children: React.ReactNode }) => (
  <div className="sf-prop">
    <Label className="sf-prop-label">{label}</Label>
    {children}
    {hint && <Hint>{hint}</Hint>}
  </div>
);

const Text = ({ value, onChange, placeholder, mono }: { value?: string; onChange: (v: string) => void; placeholder?: string; mono?: boolean }) =>
  <Input value={value ?? ""} placeholder={placeholder} className={mono ? "sf-mono" : ""} onChange={(e) => onChange(String(e.value ?? ""))} />;

const Area = ({ value, onChange, rows, mono, placeholder }: { value?: string; onChange: (v: string) => void; rows?: number; mono?: boolean; placeholder?: string }) =>
  <TextArea value={value ?? ""} rows={rows || 4} placeholder={placeholder} className={mono ? "sf-mono" : ""} onChange={(e) => onChange(String(e.value ?? ""))} />;

const Num = ({ value, onChange, min, max }: { value?: number; onChange: (v: number | undefined) => void; min?: number; max?: number }) =>
  <NumericTextBox value={value ?? null} min={min} max={max} onChange={(e) => onChange(e.value == null ? undefined : e.value)} />;

function Select<T extends string>({ value, data, onChange, placeholder }: { value?: T; data: { value: T; text: string }[]; onChange: (v: T) => void; placeholder?: string }) {
  const hit = data.find((d) => d.value === value);
  return <DropDownList data={data} textField="text" dataItemKey="value" value={hit || (placeholder ? null : data[0])}
    defaultItem={placeholder ? { value: "", text: placeholder } : undefined}
    onChange={(e) => e.value && e.value.value !== "" && onChange(e.value.value)} />;
}

/* ------------------------------------------------ panel */

export function PropertiesPanel(p: Props) {
  if (!p.node) return <aside className="sf-props"><FormSettingsPanel {...p} /></aside>;
  return <NodePanel {...p} node={p.node} key={p.node.key} />;
}

let lastTab = 0; // keep the chosen tab when the selection changes

function NodePanel(p: Props & { node: FormNode }) {
  const n = p.node;
  const [tab, setTab] = React.useState(lastTab);
  const upd = (fn: (n: FormNode) => void) => p.dispatch({ type: "updateNode", key: n.key, fn });
  return (
    <aside className="sf-props">
      <div className="sf-props-title">
        <span className="sf-props-type">{typeTitle(n.type)}</span>
        <strong>{n.title || n.key}</strong>
      </div>
      <TabStrip selected={tab} onSelect={(e) => { lastTab = e.selected; setTab(e.selected); }} className="sf-props-tabs">
        <TabStripTab title="Proprietà"><GeneralTab {...p} node={n} upd={upd} /></TabStripTab>
        <TabStripTab title="Regole"><RulesTab {...p} node={n} upd={upd} /></TabStripTab>
        <TabStripTab title="Stile/JS"><AdvancedTab node={n} upd={upd} /></TabStripTab>
      </TabStrip>
    </aside>
  );
}

/* ------------------------------------------------ general */

function GeneralTab({ node: n, upd, fields, doc, view, dispatch }: Props & { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  const pr = n.props;
  const keyErr = !/^[A-Za-z_][A-Za-z0-9_]{0,31}$/.test(n.key);
  return (
    <div className="sf-props-body">
      <Row label="Nome interno (key)" hint={keyErr ? "Solo lettere, numeri e _ (max 32)" : "Usato da regole e script"}>
        <KeyInput value={n.key} onCommit={(k) => {
          if (!/^[A-Za-z_][A-Za-z0-9_]{0,31}$/.test(k) || k === n.key) return;
          if (allFields(doc.views[view]?.root || []).some((x) => x.key === k)) return;
          const old = n.key;
          upd((x) => { x.key = k; });
          dispatch({ type: "select", key: k });
          renameRuleRefs(doc, view, old, k, dispatch);
        }} />
      </Row>

      {n.kind === "field" && <>
        <Row label="Etichetta"><Text value={n.title} onChange={(v) => upd((x) => { x.title = v; })} /></Row>
        {n.type !== "attachments" && <BindingRow node={n} fields={fields} upd={upd} />}
        <Row label="Descrizione / suggerimento"><Text value={pr.description} onChange={(v) => upd((x) => { x.props.description = v || undefined; })} /></Row>
        {!["boolean", "rating", "attachments", "table"].includes(n.type) &&
          <Row label="Segnaposto"><Text value={pr.placeholder} onChange={(v) => upd((x) => { x.props.placeholder = v || undefined; })} /></Row>}
        <div className="sf-prop-flags">
          <Checkbox label="Obbligatorio" checked={!!pr.required} onChange={(e) => upd((x) => { x.props.required = !!e.value; })} />
          <Checkbox label="Sola lettura" checked={!!pr.readonly} onChange={(e) => upd((x) => { x.props.readonly = !!e.value; })} />
          <Checkbox label="Nascosto" checked={!!pr.hidden} onChange={(e) => upd((x) => { x.props.hidden = !!e.value; })} />
        </div>
        <TypeSpecific node={n} upd={upd} />
        {!["attachments", "table", "lookup"].includes(n.type) &&
          <Row label="Valore predefinito" hint="Token: {currentUser} {userId} {today} {now} · Persona: me">
            <Text value={pr.defaultValue == null ? "" : String(pr.defaultValue)} onChange={(v) => upd((x) => { x.props.defaultValue = v === "" ? undefined : v; })} />
          </Row>}
        <ValidationRows node={n} upd={upd} />
      </>}

      {n.kind === "control" && <ControlProps node={n} upd={upd} />}
      {n.kind === "container" && <ContainerProps node={n} upd={upd} />}
    </div>
  );
}

function KeyInput({ value, onCommit }: { value: string; onCommit: (v: string) => void }) {
  const [v, setV] = React.useState(value);
  React.useEffect(() => setV(value), [value]);
  return <Input value={v} className="sf-mono" onChange={(e) => setV(String(e.value))} onBlur={() => onCommit(v.trim())}
    onKeyDown={(e) => { if (e.key === "Enter") onCommit(v.trim()); }} />;
}

function renameRuleRefs(doc: FormDocument, view: ViewName, from: string, to: string, dispatch: React.Dispatch<Action>) {
  const nodes: FormNode[] = [];
  const walkAll = (l: FormNode[]) => l.forEach((x) => {
    nodes.push(x);
    if (x.type === "columns") ((x.columns || []) as ColumnSlot[]).forEach((c) => walkAll(c.children));
    (x.items || []).forEach((i) => walkAll(i.children));
  });
  walkAll(doc.views[view]?.root || []);
  nodes.forEach((x) => {
    const r = x.props.rules;
    if (!r) return;
    const uses = (["visible", "readonly", "required"] as const).some((k) => r[k]?.some((c) => c.field === from));
    if (uses) dispatch({ type: "updateNode", key: x.key === from ? to : x.key, fn: (m) => {
      (["visible", "readonly", "required"] as const).forEach((k) => m.props.rules?.[k]?.forEach((c) => { if (c.field === from) c.field = to; }));
    } });
  });
}

function BindingRow({ node: n, fields, upd }: { node: FormNode; fields: SpField[]; upd: (fn: (n: FormNode) => void) => void }) {
  const fams = COMPATIBLE[n.type as FieldType] || [];
  const compatible = fields.filter((f) => fams.includes(f.family));
  const data = [{ value: "", text: "— nessuna (campo non salvato) —" }, ...compatible.map((f) => ({ value: f.name, text: `${f.title} (${f.name})` }))];
  const missing = n.bind?.field && !fields.some((f) => f.name === n.bind!.field);
  return (
    <Row label="Colonna SharePoint" hint={missing ? `⚠ La colonna "${n.bind!.field}" non esiste nella lista` : fields.length ? `Tipi compatibili: ${fams.join(", ")}` : "Nessuna lista collegata"}>
      <Select value={n.bind?.field || ""} data={data} onChange={(v) => upd((x) => applyBinding(x, fields.find((f) => f.name === v) || null))} />
    </Row>
  );
}

function TypeSpecific({ node: n, upd }: { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  const pr = n.props;
  switch (n.type) {
    case "singleText":
      return <Row label="Maschera di input" hint="Es. 00000 (CAP), (999) 000-0000, LL00 L000 0000 · vuoto = testo libero">
        <Text value={pr.mask} mono onChange={(v) => upd((x) => { x.props.mask = v || undefined; })} /></Row>;
    case "multiText":
      return <>
        <Row label="Righe"><Num value={pr.rows ?? 4} min={2} max={30} onChange={(v) => upd((x) => { x.props.rows = v; })} /></Row>
        <Row label="Visualizza come"><Select value={(pr.showAs as any) || "plain"} data={[{ value: "plain", text: "Testo semplice" }, { value: "html", text: "Testo RTF (HTML in sola visualizzazione)" }]}
          onChange={(v) => upd((x) => { x.props.showAs = v; })} /></Row>
      </>;
    case "number":
      return <Row label="Decimali"><Num value={pr.decimals} min={0} max={8} onChange={(v) => upd((x) => { x.props.decimals = v; })} /></Row>;
    case "currency":
      return <>
        <Row label="Valuta (ISO)"><Text value={pr.currency || "EUR"} onChange={(v) => upd((x) => { x.props.currency = v.toUpperCase().slice(0, 3); })} /></Row>
        <Row label="Decimali"><Num value={pr.decimals ?? 2} min={0} max={4} onChange={(v) => upd((x) => { x.props.decimals = v; })} /></Row>
      </>;
    case "rating":
      return <Row label="Numero stelle"><Num value={pr.max ?? 5} min={3} max={10} onChange={(v) => upd((x) => { x.props.max = v; })} /></Row>;
    case "boolean":
      return <Row label="Visualizza come"><Select value={(pr.showAs as any) || "toggle"} data={[{ value: "toggle", text: "Interruttore" }, { value: "checkbox", text: "Casella di controllo" }, { value: "radio", text: "Sì / No" }]}
        onChange={(v) => upd((x) => { x.props.showAs = v; })} /></Row>;
    case "user":
      return <>
        <Row label="Selezione"><Select value={(pr.showAs as any) || "user"} data={[{ value: "user", text: "Solo persone" }, { value: "group", text: "Persone e gruppi" }]}
          onChange={(v) => upd((x) => { x.props.showAs = v; })} /></Row>
        <div className="sf-prop-flags"><Checkbox label="Valori multipli" checked={!!pr.multiple} onChange={(e) => upd((x) => { x.props.multiple = !!e.value; })} /></div>
      </>;
    case "lookup":
      return <>
        <Row label="Lista di origine (Guid)" hint="Compilato automaticamente dal collegamento alla colonna"><Text value={n.bind?.list} mono onChange={(v) => upd((x) => { x.bind = { ...(x.bind || {}), list: v || undefined }; })} /></Row>
        <Row label="Campo visualizzato"><Text value={n.bind?.displayField || "Title"} onChange={(v) => upd((x) => { x.bind = { ...(x.bind || {}), displayField: v || "Title" }; })} /></Row>
        <div className="sf-prop-flags"><Checkbox label="Valori multipli" checked={!!pr.multiple} onChange={(e) => upd((x) => { x.props.multiple = !!e.value; })} /></div>
      </>;
    case "choice":
      return <>
        <Row label="Visualizza come"><Select value={(pr.showAs as any) || "dropdown"} data={[{ value: "dropdown", text: "Elenco a discesa" }, { value: "radio", text: "Pulsanti di opzione" }, { value: "checkbox", text: "Caselle di controllo" }]}
          onChange={(v) => upd((x) => { x.props.showAs = v; if (v === "checkbox") x.props.multiple = true; })} /></Row>
        {pr.showAs === "radio" && <Row label="Disposizione"><Select value={(pr.layout as any) || "vertical"} data={[{ value: "vertical", text: "Verticale" }, { value: "horizontal", text: "Orizzontale" }]} onChange={(v) => upd((x) => { x.props.layout = v; })} /></Row>}
        <div className="sf-prop-flags"><Checkbox label="Selezione multipla" checked={!!pr.multiple} onChange={(e) => upd((x) => { x.props.multiple = !!e.value; })} /></div>
        <Row label="Opzioni" hint="Una per riga. Formato: valore oppure valore|testo">
          <LinesEditor value={(pr.options || []).map((o) => (o.value === o.text ? o.value : `${o.value}|${o.text}`)).join("\n")}
            onChange={(t) => upd((x) => {
              x.props.options = t.split("\n").map((l) => l.trim()).filter(Boolean).map((l) => {
                const [v, ...rest] = l.split("|"); return { value: v.trim(), text: (rest.join("|") || v).trim() };
              });
            })} />
        </Row>
      </>;
    case "table":
      return <Row label="Colonne" hint="Una per riga: nome|titolo|tipo (text, number, date). Salvata come JSON in una colonna Note.">
        <LinesEditor value={((n.columns || []) as TableColumn[]).map((c) => `${c.name}|${c.title}|${c.type || "text"}`).join("\n")}
          onChange={(t) => upd((x) => {
            x.columns = t.split("\n").map((l) => l.trim()).filter(Boolean).map((l) => {
              const [name, title, type] = l.split("|").map((s) => s && s.trim());
              return { name, title: title || name, type: (["text", "number", "date"].includes(type) ? type : "text") as TableColumn["type"] };
            });
          })} />
      </Row>;
    default: return null;
  }
}

/** Textarea that commits on blur (avoids re-parsing on every keystroke). */
function LinesEditor({ value, onChange }: { value: string; onChange: (v: string) => void }) {
  const [v, setV] = React.useState(value);
  React.useEffect(() => setV(value), [value]);
  return <TextArea value={v} rows={6} className="sf-mono" onChange={(e) => setV(String(e.value))} onBlur={() => v !== value && onChange(v)} />;
}

function ValidationRows({ node: n, upd }: { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  const v = n.props.validation || {};
  const set = (patch: Record<string, unknown>) => upd((x) => {
    const merged: Record<string, unknown> = { ...(x.props.validation || {}), ...patch };
    Object.keys(merged).forEach((k) => (merged[k] === undefined || merged[k] === "") && delete merged[k]);
    x.props.validation = Object.keys(merged).length ? merged : undefined;
  });
  const isText = n.type === "singleText" || n.type === "multiText";
  const isNum = n.type === "number" || n.type === "currency";
  if (!isText && !isNum) return null;
  return (
    <fieldset className="sf-prop-group">
      <legend>Validazione</legend>
      {isText && <div className="sf-prop-2">
        <Row label="Lunghezza min"><Num value={v.minLength} min={0} onChange={(x) => set({ minLength: x })} /></Row>
        <Row label="Lunghezza max"><Num value={v.maxLength} min={0} onChange={(x) => set({ maxLength: x })} /></Row>
      </div>}
      {isNum && <div className="sf-prop-2">
        <Row label="Minimo"><Num value={v.min} onChange={(x) => set({ min: x })} /></Row>
        <Row label="Massimo"><Num value={v.max} onChange={(x) => set({ max: x })} /></Row>
      </div>}
      {isText && <Row label="Espressione regolare" hint="Es. ^[A-Z]{6}\d{2}[A-Z]\d{2}[A-Z]\d{3}[A-Z]$ (codice fiscale)">
        <Text value={v.pattern} mono onChange={(x) => set({ pattern: x })} /></Row>}
      <Row label="Messaggio di errore"><Text value={v.message} onChange={(x) => set({ message: x })} /></Row>
    </fieldset>
  );
}

function ControlProps({ node: n, upd }: { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  const pr = n.props;
  switch (n.type) {
    case "heading": return <>
      <Row label="Testo"><Text value={pr.text} onChange={(v) => upd((x) => { x.props.text = v; })} /></Row>
      <Row label="Livello"><Select value={String(pr.level || 2) as any} data={["1", "2", "3", "4"].map((l) => ({ value: l, text: "H" + l }))} onChange={(v) => upd((x) => { x.props.level = Number(v); })} /></Row>
    </>;
    case "label": return <Row label="Testo"><Area value={pr.text} onChange={(v) => upd((x) => { x.props.text = v; })} /></Row>;
    case "html": return <Row label="HTML" hint="Script e attributi on* vengono rimossi in fase di rendering"><Area value={pr.source} rows={10} mono onChange={(v) => upd((x) => { x.props.source = v; })} /></Row>;
    case "image": return <>
      <Row label="URL immagine"><Text value={pr.src} placeholder="/sites/.../SiteAssets/logo.png" onChange={(v) => upd((x) => { x.props.src = v; })} /></Row>
      <Row label="Testo alternativo"><Text value={pr.alt} onChange={(v) => upd((x) => { x.props.alt = v; })} /></Row>
      <Row label="Larghezza" hint="Es. 200px o 50%"><Text value={pr.width} onChange={(v) => upd((x) => { x.props.width = v || undefined; })} /></Row>
    </>;
    case "button": return <>
      <Row label="Testo"><Text value={pr.caption} onChange={(v) => upd((x) => { x.props.caption = v; })} /></Row>
      <Row label="Azione"><Select value={(pr.action as any) || "url"} data={[{ value: "submit", text: "Salva" }, { value: "cancel", text: "Chiudi" }, { value: "url", text: "Apri URL" }, { value: "js", text: "Esegui JavaScript" }]}
        onChange={(v) => upd((x) => { x.props.action = v; })} /></Row>
      {pr.action === "url" && <Row label="URL"><Text value={pr.url} onChange={(v) => upd((x) => { x.props.url = v; })} /></Row>}
      {pr.action === "js" && <Row label="Codice" hint="Variabile disponibile: form (getValue, setValue, values, ds)"><Area value={pr.code} rows={8} mono onChange={(v) => upd((x) => { x.props.code = v; })} /></Row>}
    </>;
    default: return null;
  }
}

function ContainerProps({ node: n, upd }: { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  if (n.type === "columns") {
    const cols = (n.columns || []) as ColumnSlot[];
    return <>
      <Row label="Larghezze colonne (su 12)" hint="Es. 6,6 · 4,4,4 · 8,4. Le colonne in eccesso spostano i contenuti nell'ultima.">
        <SpanEditor spans={cols.map((c) => c.span)} onChange={(spans) => upd((x) => {
          const old = (x.columns || []) as ColumnSlot[];
          const next = spans.map((s, i) => ({ span: s, children: old[i] ? old[i].children : [] }));
          old.slice(spans.length).forEach((c) => next[next.length - 1].children.push(...c.children));
          x.columns = next;
        })} />
      </Row>
    </>;
  }
  const items = n.items || [];
  const label = n.type === "wizard" ? "Passi" : n.type === "accordion" ? "Sezioni" : "Schede";
  return (
    <fieldset className="sf-prop-group">
      <legend>{label}</legend>
      {items.map((it, i) => (
        <div key={i} className="sf-item-row">
          <Input value={it.title} onChange={(e) => upd((x) => { x.items![i].title = String(e.value); })} />
          <Button fillMode="flat" svgIcon={arrowUpIcon} disabled={i === 0} title="Su" onClick={() => upd((x) => { const a = x.items!; [a[i - 1], a[i]] = [a[i], a[i - 1]]; })} />
          <Button fillMode="flat" svgIcon={arrowDownIcon} disabled={i === items.length - 1} title="Giù" onClick={() => upd((x) => { const a = x.items!; [a[i + 1], a[i]] = [a[i], a[i + 1]]; })} />
          <Button fillMode="flat" svgIcon={trashIcon} disabled={items.length <= 1} title={it.children.length ? "Elimina (i componenti passano alla precedente)" : "Elimina"}
            onClick={() => upd((x) => { const a = x.items!; const [gone] = a.splice(i, 1); a[Math.max(0, i - 1)].children.push(...gone.children); })} />
        </div>
      ))}
      <Button svgIcon={plusIcon} fillMode="flat" themeColor="primary" onClick={() => upd((x) => { x.items = [...(x.items || []), { title: `${label.slice(0, -1)}${label.endsWith("i") ? "o" : "a"} ${items.length + 1}`, children: [] }]; })}>Aggiungi</Button>
    </fieldset>
  );
}

function SpanEditor({ spans, onChange }: { spans: number[]; onChange: (s: number[]) => void }) {
  const [v, setV] = React.useState(spans.join(","));
  React.useEffect(() => setV(spans.join(",")), [spans.join(",")]);
  const commit = () => {
    const s = v.split(/[,; ]+/).map((x) => parseInt(x, 10)).filter((x) => x > 0 && x <= 12).slice(0, 6);
    if (s.length) onChange(s);
  };
  return <Input value={v} onChange={(e) => setV(String(e.value))} onBlur={commit} onKeyDown={(e) => e.key === "Enter" && commit()} />;
}

/* ------------------------------------------------ rules */

const OPS: { value: RuleOp; text: string }[] = [
  { value: "eq", text: "è uguale a" }, { value: "neq", text: "è diverso da" }, { value: "contains", text: "contiene" },
  { value: "empty", text: "è vuoto" }, { value: "notempty", text: "non è vuoto" }, { value: "gt", text: "è maggiore di" }, { value: "lt", text: "è minore di" }
];

function RulesTab({ node: n, upd, doc, view }: Props & { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  const fieldsInView = allFields(doc.views[view]?.root || []).filter((f) => f.key !== n.key);
  const kinds: { k: keyof NodeRules; title: string; hint: string }[] = [
    { k: "visible", title: "Visibile quando", hint: "Se vuoto il componente è sempre visibile" },
    ...(n.kind === "field" ? [
      { k: "required" as const, title: "Obbligatorio quando", hint: "In aggiunta al flag Obbligatorio" },
      { k: "readonly" as const, title: "Sola lettura quando", hint: "Il valore non viene salvato quando è in sola lettura" }
    ] : [])
  ];
  return (
    <div className="sf-props-body">
      {!fieldsInView.length && <Hint>Aggiungi altri campi alla vista per creare regole condizionali.</Hint>}
      {kinds.map(({ k, title, hint }) => (
        <RuleEditor key={k} title={title} hint={hint} fields={fieldsInView} rules={n.props.rules?.[k] || []}
          onChange={(rs) => upd((x) => {
            const r: NodeRules = { ...(x.props.rules || {}), [k]: rs.length ? rs : undefined };
            (Object.keys(r) as (keyof NodeRules)[]).forEach((kk) => r[kk] === undefined && delete r[kk]);
            x.props.rules = Object.keys(r).length ? r : undefined;
          })} />
      ))}
    </div>
  );
}

function RuleEditor({ title, hint, fields, rules, onChange }: { title: string; hint: string; fields: FormNode[]; rules: RuleCondition[]; onChange: (r: RuleCondition[]) => void }) {
  const fdata = fields.map((f) => ({ value: f.key, text: f.title ? `${f.title} (${f.key})` : f.key }));
  const set = (i: number, patch: Partial<RuleCondition>) => onChange(rules.map((r, j) => (j === i ? { ...r, ...patch } : r)));
  return (
    <fieldset className="sf-prop-group">
      <legend>{title}</legend>
      {rules.map((r, i) => {
        const f = fields.find((x) => x.key === r.field);
        const opts = f?.props.options;
        return (
          <div key={i} className="sf-rule">
            <div className="sf-rule-l1">
              {i > 0 && <div className="sf-rule-logic"><Select value={r.logic || "and"} data={[{ value: "and", text: "E" }, { value: "or", text: "O" }]} onChange={(v) => set(i, { logic: v as "and" | "or" })} /></div>}
              <Select value={r.field} data={fdata} placeholder="Campo..." onChange={(v) => set(i, { field: v, value: "" })} />
              <Button fillMode="flat" svgIcon={trashIcon} title="Rimuovi condizione" onClick={() => onChange(rules.filter((_, j) => j !== i))} />
            </div>
            <div className="sf-rule-l2">
              <Select value={r.op} data={OPS} onChange={(v) => set(i, { op: v })} />
              {r.op !== "empty" && r.op !== "notempty" && (opts && opts.length
                ? <Select value={r.value || ""} placeholder="Valore..." data={opts.map((o) => ({ value: o.value, text: o.text }))} onChange={(v) => set(i, { value: v })} />
                : f?.type === "boolean"
                  ? <Select value={r.value || ""} placeholder="Valore..." data={[{ value: "true", text: "Sì" }, { value: "false", text: "No" }]} onChange={(v) => set(i, { value: v })} />
                  : <Input value={r.value || ""} placeholder="valore o {token}" onChange={(e) => set(i, { value: String(e.value) })} />)}
            </div>
          </div>
        );
      })}
      <Button svgIcon={plusIcon} fillMode="flat" themeColor="primary" disabled={!fields.length}
        onClick={() => onChange([...rules, { field: "", op: "eq", value: "", logic: "and" }])}>Aggiungi condizione</Button>
      <Hint>{hint}</Hint>
    </fieldset>
  );
}

/* ------------------------------------------------ advanced */

function AdvancedTab({ node: n, upd }: { node: FormNode; upd: (fn: (n: FormNode) => void) => void }) {
  const css = n.props.css || {};
  const setCss = (patch: Record<string, string | undefined>) => upd((x) => {
    const c: Record<string, string | undefined> = { ...(x.props.css || {}), ...patch };
    Object.keys(c).forEach((k) => !c[k] && delete c[k]);
    x.props.css = Object.keys(c).length ? c : undefined;
  });
  return (
    <div className="sf-props-body">
      <Row label="Classe CSS"><Text value={css.class} mono onChange={(v) => setCss({ class: v })} /></Row>
      <Row label="Larghezza" hint="Es. 50%, 320px"><Text value={css.width} onChange={(v) => setCss({ width: v })} /></Row>
      {n.kind === "field" && <>
        <Row label="onChanged" hint="Eseguito a ogni modifica. Variabili: value, form">
          <Area value={n.props.js?.onChanged} rows={6} mono placeholder={"if (value === 'IT') form.setValue('Reparto', 'IT');"}
            onChange={(v) => upd((x) => { x.props.js = { ...(x.props.js || {}), onChanged: v || undefined }; })} /></Row>
        <Row label="onValidating" hint="return false o un messaggio per bloccare il salvataggio">
          <Area value={n.props.js?.onValidating} rows={6} mono placeholder={"if (value && value.length < 3) return 'Troppo corto';"}
            onChange={(v) => upd((x) => { x.props.js = { ...(x.props.js || {}), onValidating: v || undefined }; })} /></Row>
      </>}
    </div>
  );
}

/* ------------------------------------------------ form settings (nothing selected) */

function FormSettingsPanel({ doc, dispatch }: Props) {
  const s = doc.settings;
  const set = (patch: Partial<typeof s>) => dispatch({ type: "settings", patch });
  const [tab, setTab] = React.useState(0);
  return (
    <>
      <div className="sf-props-title"><span className="sf-props-type">Form</span><strong>{doc.meta.name || "Impostazioni"}</strong></div>
      <TabStrip selected={tab} onSelect={(e) => setTab(e.selected)} className="sf-props-tabs">
        <TabStripTab title="Generale">
          <div className="sf-props-body">
            <Row label="Nome form"><Text value={doc.meta.name} onChange={(v) => dispatch({ type: "meta", patch: { name: v } })} /></Row>
            <Row label="Colore tema">
              <div className="sf-swatches">
                {Object.entries(THEMES).map(([k, c]) => (
                  <button type="button" key={k} title={k} aria-label={k} className={"sf-swatch" + (s.theme === k ? " on" : "")} style={{ background: c }} onClick={() => set({ theme: k })} />
                ))}
                <input type="color" title="Personalizzato" value={s.theme?.startsWith("#") ? s.theme : "#0f6cbd"} onChange={(e) => set({ theme: e.target.value })} />
              </div>
            </Row>
            <Row label="Posizione etichette"><Select value={s.labelPosition || "top"} data={[{ value: "top", text: "Sopra" }, { value: "left", text: "A sinistra" }]} onChange={(v) => set({ labelPosition: v })} /></Row>
            <Row label="Larghezza massima (px)" hint="Vuoto = tutta la larghezza"><Num value={s.maxWidth} min={320} onChange={(v) => set({ maxWidth: v })} /></Row>
            <div className="sf-prop-flags"><Switch checked={s.toolbar !== false} onChange={(e) => set({ toolbar: e.value })} /> <span>Barra Salva/Annulla</span></div>
            <div className="sf-prop-2">
              <Row label="Testo Salva"><Text value={s.submitCaption} onChange={(v) => set({ submitCaption: v })} /></Row>
              <Row label="Testo Annulla"><Text value={s.cancelCaption} onChange={(v) => set({ cancelCaption: v })} /></Row>
            </div>
            <Row label="Dopo il salvataggio"><Select value={s.afterSubmit || "close"} data={[{ value: "close", text: "Torna alla lista" }, { value: "redirect", text: "Vai a un URL" }, { value: "stay", text: "Resta sulla form" }]} onChange={(v) => set({ afterSubmit: v })} /></Row>
            {s.afterSubmit === "redirect" && <Row label="URL di reindirizzamento" hint="{itemId} viene sostituito con l'ID salvato"><Text value={s.redirectUrl} onChange={(v) => set({ redirectUrl: v })} /></Row>}
          </div>
        </TabStripTab>
        <TabStripTab title="CSS">
          <div className="sf-props-body">
            <Row label="CSS personalizzato" hint="Le regole vengono applicate solo dentro la form"><Area value={s.css} rows={18} mono placeholder={".sf-heading { color: #444; }"} onChange={(v) => set({ css: v || undefined })} /></Row>
          </div>
        </TabStripTab>
        <TabStripTab title="JavaScript">
          <div className="sf-props-body">
            {(["onReady", "onBeforeSubmit", "onSubmitted"] as const).map((k) => (
              <Row key={k} label={k} hint={k === "onBeforeSubmit" ? "return false per annullare il salvataggio" : k === "onSubmitted" ? "Variabili: form, itemId" : "Variabile: form"}>
                <Area value={s.js?.[k]} rows={6} mono onChange={(v) => set({ js: { ...(s.js || {}), [k]: v || undefined } })} />
              </Row>
            ))}
          </div>
        </TabStripTab>
      </TabStrip>
    </>
  );
}
