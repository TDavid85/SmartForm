/* =========================================================================
 * WYSIWYG canvas. Native HTML5 drag & drop (KendoReact Drag&Drop / Sortable are
 * premium): palette items, SharePoint columns and existing nodes can be dropped
 * between nodes and inside every container slot.
 * ========================================================================= */
import * as React from "react";
import { Button } from "@progress/kendo-react-buttons";
import { SvgIcon } from "@progress/kendo-react-common";
import { Label } from "@progress/kendo-react-labels";
import { arrowUpIcon, arrowDownIcon, copyIcon, trashIcon, handleDragIcon, levelUpIcon } from "@progress/kendo-svg-icons";
import { ColumnSlot, FormNode, typeTitle } from "../model/schema";
import type { IDataService } from "../sp/types";
import { FieldWidget, sanitize } from "../runtime/widgets";
import { defaultValue } from "../runtime/values";
import type { Action, DropTarget } from "./state";
import { iconForType } from "./icons";

/* ------------------------------------------------ drag payload (shared) */

export type DragPayload =
  | { from: "palette"; index: [number, number] }
  | { from: "spfield"; name: string }
  | { from: "node"; key: string };

let current: DragPayload | null = null;
export const dnd = {
  start(e: React.DragEvent, p: DragPayload) {
    current = p;
    e.dataTransfer.effectAllowed = p.from === "node" ? "move" : "copy";
    try { e.dataTransfer.setData("text/plain", JSON.stringify(p)); } catch { /* IE */ }
    document.body.classList.add("sf-dragging");
  },
  end() { current = null; document.body.classList.remove("sf-dragging"); },
  get(): DragPayload | null { return current; }
};

interface CanvasCtx {
  selected: string | null;
  dispatch: React.Dispatch<Action>;
  onDrop: (p: DragPayload, t: DropTarget) => void;
  ds: IDataService;
  parentOf: (key: string) => string | null;
}

const RT = { mode: "new" as const, userName: "Utente", userId: 0, listId: "", itemId: 0 };

/* ------------------------------------------------ drop zone */

function DropZone({ target, ctx, empty, label }: { target: DropTarget; ctx: CanvasCtx; empty?: boolean; label?: string }) {
  const [over, setOver] = React.useState(false);
  return (
    <div className={"sf-dz" + (empty ? " sf-dz-empty" : "") + (over ? " sf-dz-over" : "")}
      onDragOver={(e) => { if (!dnd.get()) return; e.preventDefault(); e.stopPropagation(); if (!over) setOver(true); }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault(); e.stopPropagation(); setOver(false);
        const p = dnd.get(); dnd.end();
        if (p) ctx.onDrop(p, target);
      }}>
      {empty && <span>{label || "Trascina qui i componenti"}</span>}
    </div>
  );
}

export function DropList({ nodes, parentKey, slot, ctx, emptyLabel }: { nodes: FormNode[]; parentKey: string | null; slot: number; ctx: CanvasCtx; emptyLabel?: string }) {
  if (!nodes.length) return <DropZone target={{ parentKey, slot, index: 0 }} ctx={ctx} empty label={emptyLabel} />;
  return (
    <>
      {nodes.map((n, i) => (
        <React.Fragment key={n.key}>
          <DropZone target={{ parentKey, slot, index: i }} ctx={ctx} />
          <DesignNode node={n} ctx={ctx} />
        </React.Fragment>
      ))}
      <DropZone target={{ parentKey, slot, index: nodes.length }} ctx={ctx} />
    </>
  );
}

/* ------------------------------------------------ node chrome */

function DesignNode({ node, ctx }: { node: FormNode; ctx: CanvasCtx }) {
  const sel = ctx.selected === node.key;
  const p = node.props || {};
  const badges: string[] = [];
  if (p.rules && (p.rules.visible?.length || p.rules.readonly?.length || p.rules.required?.length)) badges.push("regole");
  if (p.hidden) badges.push("nascosto");
  if (p.readonly) badges.push("sola lettura");
  if (node.kind === "field" && !node.bind?.field && node.type !== "attachments") badges.push("non collegato");

  return (
    <div className={`sf-dn sf-dn-${node.kind}` + (sel ? " sf-dn-sel" : "") + (p.hidden ? " sf-dn-hidden" : "")}
      draggable onDragStart={(e) => { e.stopPropagation(); dnd.start(e, { from: "node", key: node.key }); }} onDragEnd={() => dnd.end()}
      onClick={(e) => { e.stopPropagation(); ctx.dispatch({ type: "select", key: node.key }); }}
      data-key={node.key} tabIndex={0}
      onKeyDown={(e) => { if (e.key === "Enter") ctx.dispatch({ type: "select", key: node.key }); }}>
      <div className="sf-dn-tag">
        <SvgIcon icon={handleDragIcon} size="small" />
        <SvgIcon icon={iconForType(node.type)} size="small" />
        <span>{node.key}</span>
        {badges.map((b) => <span key={b} className="sf-badge">{b}</span>)}
      </div>
      {sel && (
        <div className="sf-dn-actions" onClick={(e) => e.stopPropagation()}>
          {ctx.parentOf(node.key) && <Button size="small" fillMode="flat" svgIcon={levelUpIcon} title="Seleziona contenitore" onClick={() => ctx.dispatch({ type: "select", key: ctx.parentOf(node.key) })} />}
          <Button size="small" fillMode="flat" svgIcon={arrowUpIcon} title="Sposta su" onClick={() => ctx.dispatch({ type: "shift", key: node.key, delta: -1 })} />
          <Button size="small" fillMode="flat" svgIcon={arrowDownIcon} title="Sposta giù" onClick={() => ctx.dispatch({ type: "shift", key: node.key, delta: 1 })} />
          <Button size="small" fillMode="flat" svgIcon={copyIcon} title="Duplica" onClick={() => ctx.dispatch({ type: "duplicate", key: node.key })} />
          <Button size="small" fillMode="flat" svgIcon={trashIcon} title="Elimina" onClick={() => ctx.dispatch({ type: "remove", key: node.key })} />
        </div>
      )}
      <NodeBody node={node} ctx={ctx} />
    </div>
  );
}

function NodeBody({ node, ctx }: { node: FormNode; ctx: CanvasCtx }) {
  const p = node.props;
  if (node.kind === "field") {
    const value = sample(node);
    return (
      <div className="sf-field" style={p.css?.width ? { width: p.css.width } : undefined}>
        <Label className="sf-label">{node.title || typeTitle(node.type)}{p.required && <span className="sf-req"> *</span>}</Label>
        <div className="sf-control sf-inert">
          <FieldWidget node={node} id={"d-" + node.key} value={value} onChange={() => { }} readOnly={!!p.readonly}
            display={false} invalid={false} ds={ctx.ds} designTime />
          {p.description && <div className="k-form-hint">{p.description}</div>}
        </div>
      </div>
    );
  }
  switch (node.type) {
    case "heading": {
      const Tag = ("h" + Math.min(4, Math.max(1, Number(p.level) || 2))) as "h2";
      return <Tag className="sf-heading">{p.text || "Titolo"}</Tag>;
    }
    case "label": return <p className="sf-text">{p.text || <i className="sf-muted">Testo vuoto</i>}</p>;
    case "html": return <div className="sf-html" dangerouslySetInnerHTML={{ __html: sanitize(p.source || "") }} />;
    case "image": return p.src ? <img src={p.src} alt={p.alt || ""} style={{ maxWidth: "100%", width: p.width || undefined }} /> : <div className="sf-placeholder">Immagine: imposta l'URL nelle proprietà</div>;
    case "divider": return <hr className="sf-divider" />;
    case "button": return <div className="sf-inert"><Button themeColor={p.action === "submit" ? "primary" : "base"}>{p.caption || "Pulsante"}</Button></div>;
    case "columns": {
      const cols = (node.columns || []) as ColumnSlot[];
      return (
        <div className="sf-columns sf-d-columns">
          {cols.map((c, i) => (
            <div key={i} className="sf-col sf-d-col" style={{ flexBasis: `calc(${(100 * (c.span || 12 / cols.length)) / 12}% - 16px)` }}>
              <DropList nodes={c.children} parentKey={node.key} slot={i} ctx={ctx} emptyLabel={`Colonna ${i + 1}`} />
            </div>
          ))}
        </div>
      );
    }
    case "tabs": case "wizard": return <SlotTabs node={node} ctx={ctx} />;
    case "accordion":
      return (
        <div className="sf-d-accordion">
          {(node.items || []).map((it, i) => (
            <div key={i} className="sf-d-acc-item">
              <div className="sf-d-acc-head">▾ {it.title}</div>
              <div className="sf-d-acc-body"><DropList nodes={it.children} parentKey={node.key} slot={i} ctx={ctx} /></div>
            </div>
          ))}
        </div>
      );
    default: return null;
  }
}

/** Tabs and wizard share the same design-time chrome: header strip + active slot. */
function SlotTabs({ node, ctx }: { node: FormNode; ctx: CanvasCtx }) {
  const [active, setActive] = React.useState(0);
  const items = node.items || [];
  const idx = Math.min(active, items.length - 1);
  const wizard = node.type === "wizard";
  return (
    <div className={wizard ? "sf-d-wizard" : "sf-d-tabs"}>
      <div className="sf-d-tabstrip">
        {items.map((it, i) => (
          <button type="button" key={i} className={"sf-d-tab" + (i === idx ? " on" : "")}
            onClick={(e) => { e.stopPropagation(); setActive(i); }}
            onDragOver={() => { if (i !== idx) setActive(i); }}>
            {wizard && <span className="sf-d-stepnum">{i + 1}</span>}{it.title}
          </button>
        ))}
      </div>
      <div className="sf-d-tabbody">
        {items[idx] && <DropList nodes={items[idx].children} parentKey={node.key} slot={idx} ctx={ctx} />}
      </div>
    </div>
  );
}

/** Realistic placeholder values so the canvas looks like the real form. */
function sample(n: FormNode): any {
  const d = defaultValue(n, RT);
  if (n.props.defaultValue !== undefined && n.props.defaultValue !== "") return d;
  switch (n.type) {
    case "rating": return 0;
    case "table": return [{}];
    default: return d;
  }
}

export type { CanvasCtx };
