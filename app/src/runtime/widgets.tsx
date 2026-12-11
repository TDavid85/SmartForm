/* =========================================================================
 * Field widgets — only KendoReact FREE components are used:
 * Input, TextArea, NumericTextBox, MaskedTextBox, Checkbox, RadioGroup, Switch,
 * Rating, DatePicker, DateTimePicker, DateInput, DropDownList, MultiSelect,
 * AutoComplete, Button, Chip. (Form, Upload, Editor, TimePicker, ComboBox are
 * premium: state, file upload and time entry are implemented here instead.)
 * ========================================================================= */
import * as React from "react";
import { Input, TextArea, NumericTextBox, MaskedTextBox, Checkbox, RadioGroup, Switch, Rating } from "@progress/kendo-react-inputs";
import { DatePicker, DateTimePicker, DateInput } from "@progress/kendo-react-dateinputs";
import { DropDownList, MultiSelect, AutoComplete } from "@progress/kendo-react-dropdowns";
import { Button, Chip } from "@progress/kendo-react-buttons";
import { SvgIcon } from "@progress/kendo-react-common";
import { paperclipIcon, trashIcon, plusIcon, xIcon, userIcon, linkIcon } from "@progress/kendo-svg-icons";
import type { ChoiceOption, FormNode } from "../model/schema";
import type { IDataService, LookupItem, SpListInfo, UserItem } from "../sp/types";
import { AttachmentsValue, displayText, tableColumns, UrlValue } from "./values";

export interface WidgetProps {
  node: FormNode;
  value: any;
  onChange: (v: any) => void;
  readOnly: boolean;
  display: boolean;      // display view: render text, not inputs
  invalid: boolean;
  ds: IDataService;
  list?: SpListInfo;
  id: string;
  /** Designer canvas: static preview, never calls SharePoint. */
  designTime?: boolean;
}

const optionsOf = (n: FormNode): ChoiceOption[] => n.props.options || [];

export function FieldWidget(p: WidgetProps): JSX.Element {
  const { node, value, onChange, readOnly, invalid, id } = p;
  const props = node.props;
  if (p.display && !["attachments", "table", "rating", "boolean", "url", "multiText"].includes(node.type))
    return <div className="sf-display">{displayText(node, value) || <span className="sf-muted">—</span>}</div>;

  switch (node.type) {
    case "singleText":
      return props.mask
        ? <MaskedTextBox id={id} mask={props.mask} value={value || ""} readonly={readOnly} valid={!invalid} onChange={(e) => onChange(e.value)} />
        : <Input id={id} value={value || ""} readOnly={readOnly} valid={!invalid} placeholder={props.placeholder} maxLength={props.validation?.maxLength} onChange={(e) => onChange(e.value)} />;

    case "multiText":
      if (p.display) return props.showAs === "html"
        ? <div className="sf-display sf-rich" dangerouslySetInnerHTML={{ __html: sanitize(String(value || "")) }} />
        : <div className="sf-display sf-pre">{value || <span className="sf-muted">—</span>}</div>;
      return <TextArea id={id} value={value || ""} rows={props.rows || 4} readOnly={readOnly} valid={!invalid} placeholder={props.placeholder} onChange={(e) => onChange(e.value)} />;

    case "number":
      return <NumericTextBox id={id} value={value ?? null} readOnly={readOnly} valid={!invalid} placeholder={props.placeholder}
        format={props.decimals != null ? "n" + props.decimals : undefined} min={props.validation?.min} max={props.validation?.max}
        onChange={(e) => onChange(e.value)} />;

    case "currency":
      return <NumericTextBox id={id} value={value ?? null} readOnly={readOnly} valid={!invalid}
        format={{ style: "currency", currency: props.currency || "EUR", minimumFractionDigits: props.decimals ?? 2 }}
        onChange={(e) => onChange(e.value)} />;

    case "choice": return <ChoiceWidget {...p} />;

    case "boolean":
      if (props.showAs === "checkbox") return <Checkbox id={id} checked={!!value} disabled={readOnly || p.display} label={props.placeholder || ""} onChange={(e) => onChange(!!e.value)} />;
      if (props.showAs === "radio")
        return <RadioGroup layout="horizontal" disabled={readOnly || p.display} value={value ? "y" : "n"}
          data={[{ label: "Sì", value: "y" }, { label: "No", value: "n" }]} onChange={(e) => onChange(e.value === "y")} />;
      return <Switch id={id} checked={!!value} disabled={readOnly || p.display} onLabel="Sì" offLabel="No" onChange={(e) => onChange(e.value)} />;

    case "date":
      return <DatePicker id={id} value={value || null} disabled={readOnly} valid={!invalid} format="dd/MM/yyyy" formatPlaceholder={{ year: "aaaa", month: "mm", day: "gg" }} onChange={(e) => onChange(e.value)} />;
    case "dateTime":
      return <DateTimePicker id={id} value={value || null} disabled={readOnly} valid={!invalid} format="dd/MM/yyyy HH:mm" formatPlaceholder={{ year: "aaaa", month: "mm", day: "gg", hour: "hh", minute: "mm" }} onChange={(e) => onChange(e.value)} />;
    case "time":
      return <DateInput id={id} value={value || null} disabled={readOnly} valid={!invalid} format="HH:mm" formatPlaceholder={{ hour: "hh", minute: "mm" }} onChange={(e) => onChange(e.value)} />;

    case "rating":
      return <Rating value={value ?? 0} max={props.max || 5} readonly={readOnly || p.display} onChange={(e) => onChange(e.value)} />;

    case "url": return <UrlWidget {...p} />;
    case "lookup": return <LookupWidget {...p} />;
    case "user": return <PeopleWidget {...p} />;
    case "attachments": return <AttachmentsWidget {...p} />;
    case "table": return <TableWidget {...p} />;
    default: return <div className="sf-muted">Tipo non supportato: {node.type}</div>;
  }
}

/* ---------------------------------------------------------------- choice */

function ChoiceWidget({ node, value, onChange, readOnly, invalid, id }: WidgetProps) {
  const opts = optionsOf(node);
  const multiple = !!node.props.multiple;
  const showAs = node.props.showAs || "dropdown";

  if (showAs === "radio" && !multiple)
    return <RadioGroup disabled={readOnly} value={value ?? null} layout={node.props.layout === "horizontal" ? "horizontal" : "vertical"}
      data={opts.map((o) => ({ label: o.text, value: o.value }))} onChange={(e) => onChange(e.value)} />;

  if (showAs === "checkbox" || (showAs === "radio" && multiple)) {
    const arr: string[] = Array.isArray(value) ? value : value ? [value] : [];
    return (
      <div className="sf-checklist">
        {opts.map((o) => (
          <Checkbox key={o.value} label={o.text} disabled={readOnly} checked={arr.includes(o.value)}
            onChange={(e) => onChange(e.value ? [...arr, o.value] : arr.filter((x) => x !== o.value))} />
        ))}
      </div>
    );
  }

  if (multiple) {
    const arr: string[] = Array.isArray(value) ? value : [];
    return <MultiSelect id={id} data={opts} textField="text" dataItemKey="value" disabled={readOnly} valid={!invalid}
      value={opts.filter((o) => arr.includes(o.value))} placeholder={node.props.placeholder}
      onChange={(e) => onChange((e.value as ChoiceOption[]).map((o) => o.value))} />;
  }
  return <DropDownList id={id} data={opts} textField="text" dataItemKey="value" disabled={readOnly} valid={!invalid}
    value={opts.find((o) => o.value === value) || null} defaultItem={{ value: null, text: node.props.placeholder || "Seleziona..." }}
    onChange={(e) => onChange(e.value ? e.value.value : null)} />;
}

/* ---------------------------------------------------------------- url */

function UrlWidget({ value, onChange, readOnly, display, invalid, id }: WidgetProps) {
  const v: UrlValue = value || { url: "", desc: "" };
  if (display)
    return v.url
      ? <a className="sf-link" href={safeUrl(v.url)} target="_blank" rel="noopener noreferrer"><SvgIcon icon={linkIcon} /> {v.desc || v.url}</a>
      : <span className="sf-muted">—</span>;
  return (
    <div className="sf-url">
      <Input id={id} placeholder="https://..." value={v.url} readOnly={readOnly} valid={!invalid} onChange={(e) => onChange({ ...v, url: e.value })} />
      <Input placeholder="Descrizione" value={v.desc} readOnly={readOnly} onChange={(e) => onChange({ ...v, desc: e.value })} />
    </div>
  );
}

/* ---------------------------------------------------------------- lookup */

function LookupWidget({ node, value, onChange, readOnly, invalid, ds, id, designTime }: WidgetProps) {
  const [data, setData] = React.useState<LookupItem[]>([]);
  const [loading, setLoading] = React.useState(false);
  const listId = node.bind?.list;
  const field = node.bind?.displayField || "Title";
  React.useEffect(() => {
    if (!listId || designTime) return;
    let live = true;
    setLoading(true);
    ds.getLookupItems(listId, field).then((d) => { if (live) setData(d); }).catch(() => { }).finally(() => live && setLoading(false));
    return () => { live = false; };
  }, [ds, listId, field, designTime]);

  if (!listId && !designTime) return <div className="sf-muted">Lookup non configurato (collega il campo a una colonna Lookup).</div>;
  if (node.props.multiple)
    return <MultiSelect id={id} data={data} textField="text" dataItemKey="id" loading={loading} disabled={readOnly} valid={!invalid}
      value={Array.isArray(value) ? value : []} onChange={(e) => onChange(e.value)} />;
  return <DropDownList id={id} data={data} textField="text" dataItemKey="id" loading={loading} disabled={readOnly} valid={!invalid}
    value={value || null} defaultItem={{ id: 0, text: "Seleziona..." }} onChange={(e) => onChange(e.value && e.value.id ? e.value : null)} />;
}

/* ---------------------------------------------------------------- people */

function PeopleWidget({ node, value, onChange, readOnly, display, invalid, ds, id }: WidgetProps) {
  const multiple = !!node.props.multiple;
  const selected: UserItem[] = Array.isArray(value) ? value : value ? [value] : [];
  const [text, setText] = React.useState("");
  const [data, setData] = React.useState<UserItem[]>([]);
  const [loading, setLoading] = React.useState(false);
  const timer = React.useRef<number>();

  const search = (q: string) => {
    window.clearTimeout(timer.current);
    if (q.length < 2) { setData([]); return; }
    timer.current = window.setTimeout(() => {
      setLoading(true);
      ds.searchUsers(q, node.props.showAs === "group").then(setData).catch(() => setData([])).finally(() => setLoading(false));
    }, 300);
  };

  const add = (u: UserItem) => {
    if (selected.some((s) => s.key === u.key)) return;
    onChange(multiple ? [...selected, u] : u);
    setText(""); setData([]);
  };
  const remove = (u: UserItem) => onChange(multiple ? selected.filter((s) => s.key !== u.key) : null);

  const chips = selected.map((u) => (
    <Chip key={u.key || u.text} text={u.text} svgIcon={userIcon} removable={!readOnly && !display} onRemove={() => remove(u)} />
  ));
  if (display) return <div className="sf-chips">{chips.length ? chips : <span className="sf-muted">—</span>}</div>;
  return (
    <div className="sf-people">
      {chips.length > 0 && <div className="sf-chips">{chips}</div>}
      {!readOnly && (multiple || !selected.length) && (
        <AutoComplete id={id} data={data} textField="text" value={text} loading={loading} valid={!invalid}
          placeholder={node.props.placeholder || "Cerca nome o e-mail..."}
          onChange={(e) => {
            const v = String(e.value ?? "");
            const hit = data.find((d) => d.text === v);
            if (hit && e.nativeEvent && (e.nativeEvent as any).type !== "input") { add(hit); return; }
            setText(v); search(v);
          }} />
      )}
    </div>
  );
}

/* ---------------------------------------------------------------- attachments */

function AttachmentsWidget({ value, onChange, readOnly, display }: WidgetProps) {
  const v: AttachmentsValue = value || { existing: [], added: [], removed: [] };
  const input = React.useRef<HTMLInputElement>(null);
  const visible = v.existing.filter((a) => !v.removed.includes(a.name));
  return (
    <div className="sf-attachments">
      {visible.map((a) => (
        <div className="sf-att" key={a.name}>
          <SvgIcon icon={paperclipIcon} />
          <a href={a.url} target="_blank" rel="noopener noreferrer">{a.name}</a>
          {!readOnly && !display && <Button fillMode="flat" size="small" svgIcon={trashIcon} title="Rimuovi" onClick={() => onChange({ ...v, removed: [...v.removed, a.name] })} />}
        </div>
      ))}
      {v.added.map((f, i) => (
        <div className="sf-att sf-att-new" key={"n" + i}>
          <SvgIcon icon={paperclipIcon} /> <span>{f.name}</span> <span className="sf-muted">({Math.ceil(f.size / 1024)} KB, da caricare)</span>
          <Button fillMode="flat" size="small" svgIcon={xIcon} title="Annulla" onClick={() => onChange({ ...v, added: v.added.filter((_, j) => j !== i) })} />
        </div>
      ))}
      {!visible.length && !v.added.length && display && <span className="sf-muted">Nessun allegato</span>}
      {!readOnly && !display && (
        <>
          <input ref={input} type="file" multiple hidden onChange={(e) => {
            const files = Array.from(e.target.files || []);
            onChange({ ...v, added: [...v.added, ...files] });
            e.target.value = "";
          }} />
          <Button svgIcon={paperclipIcon} onClick={() => input.current?.click()}>Aggiungi allegati</Button>
        </>
      )}
    </div>
  );
}

/* ---------------------------------------------------------------- data table */

function TableWidget({ node, value, onChange, readOnly, display }: WidgetProps) {
  const cols = tableColumns(node);
  const rows: Record<string, any>[] = Array.isArray(value) ? value : [];
  const set = (i: number, c: string, v: any) => onChange(rows.map((r, j) => (j === i ? { ...r, [c]: v } : r)));
  const ro = readOnly || display;
  return (
    <div className="sf-table-wrap">
      <table className="sf-table">
        <thead><tr>{cols.map((c) => <th key={c.name}>{c.title}</th>)}{!ro && <th style={{ width: 40 }} />}</tr></thead>
        <tbody>
          {rows.map((r, i) => (
            <tr key={i}>
              {cols.map((c) => (
                <td key={c.name}>
                  {ro ? String(r[c.name] ?? "") : c.type === "number"
                    ? <NumericTextBox value={r[c.name] ?? null} onChange={(e) => set(i, c.name, e.value)} />
                    : c.type === "date"
                      ? <DatePicker value={r[c.name] ? new Date(r[c.name]) : null} format="dd/MM/yyyy" onChange={(e) => set(i, c.name, e.value ? e.value.toISOString() : null)} />
                      : <Input value={r[c.name] ?? ""} onChange={(e) => set(i, c.name, e.value)} />}
                </td>
              ))}
              {!ro && <td><Button fillMode="flat" svgIcon={trashIcon} title="Elimina riga" onClick={() => onChange(rows.filter((_, j) => j !== i))} /></td>}
            </tr>
          ))}
          {!rows.length && <tr><td colSpan={cols.length + 1} className="sf-muted">Nessuna riga</td></tr>}
        </tbody>
      </table>
      {!ro && <Button svgIcon={plusIcon} fillMode="flat" themeColor="primary" onClick={() => onChange([...rows, {}])}>Aggiungi riga</Button>}
    </div>
  );
}

/* ---------------------------------------------------------------- utils */

export function safeUrl(u: string): string {
  return /^(https?:|mailto:|\/)/i.test(u.trim()) ? u : "#";
}

/** Minimal HTML sanitizer for designer-authored / rich text content. */
export function sanitize(html: string): string {
  const doc = new DOMParser().parseFromString(html, "text/html");
  doc.querySelectorAll("script,iframe,object,embed,style,link,meta").forEach((e) => e.remove());
  doc.querySelectorAll("*").forEach((el) => {
    Array.from(el.attributes).forEach((a) => {
      if (/^on/i.test(a.name) || (/^(href|src|xlink:href)$/i.test(a.name) && /^\s*javascript:/i.test(a.value))) el.removeAttribute(a.name);
    });
  });
  return doc.body.innerHTML;
}
