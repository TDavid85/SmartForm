import * as React from "react";
import { Input } from "@progress/kendo-react-inputs";
import { SvgIcon } from "@progress/kendo-react-common";
import { chevronDownIcon, chevronRightIcon, searchIcon, checkIcon } from "@progress/kendo-svg-icons";
import { CATALOG } from "../model/schema";
import type { SpField } from "../sp/types";
import { dnd, DragPayload } from "./Canvas";
import { iconFor, iconForType } from "./icons";
import { typeForField } from "./binding";

interface Props {
  fields: SpField[];
  usedFields: Set<string>;
  onAdd: (p: DragPayload) => void;   // click = append after selection
  listTitle?: string;
}

export function Palette({ fields, usedFields, onAdd, listTitle }: Props) {
  const [q, setQ] = React.useState("");
  const [closed, setClosed] = React.useState<Record<string, boolean>>({});
  const match = (s: string) => !q || s.toLowerCase().includes(q.toLowerCase());
  const toggle = (k: string) => setClosed((c) => ({ ...c, [k]: !c[k] }));

  const Section = ({ id, title, count, children }: { id: string; title: string; count?: number; children: React.ReactNode }) => (
    <div className="sf-pal-sec">
      <button type="button" className="sf-pal-head" onClick={() => toggle(id)} aria-expanded={!closed[id]}>
        <SvgIcon icon={closed[id] ? chevronRightIcon : chevronDownIcon} size="small" />
        <span>{title}</span>{count != null && <span className="sf-pal-count">{count}</span>}
      </button>
      {!closed[id] && <div className="sf-pal-items">{children}</div>}
    </div>
  );

  const spFields = fields.filter((f) => match(f.title) || match(f.name));
  return (
    <aside className="sf-palette" aria-label="Componenti">
      <div className="sf-pal-search">
        <Input value={q} placeholder="Cerca componenti e colonne" onChange={(e) => setQ(String(e.value))} />
        <SvgIcon icon={searchIcon} className="sf-pal-search-ico" />
      </div>
      <div className="sf-pal-scroll">
        {fields.length > 0 && (
          <Section id="sp" title={"Colonne" + (listTitle ? " · " + listTitle : "")} count={spFields.length}>
            {spFields.map((f) => (
              <div key={f.name} className={"sf-pal-item sf-pal-sp" + (usedFields.has(f.name) ? " used" : "")} draggable
                title={`${f.title} (${f.name}) - ${f.typeAsString}`}
                onDragStart={(e) => dnd.start(e, { from: "spfield", name: f.name })} onDragEnd={() => dnd.end()}
                onDoubleClick={() => onAdd({ from: "spfield", name: f.name })}>
                <SvgIcon icon={iconForType(typeForField(f))} />
                <span className="sf-pal-label">{f.title}{f.required && <span className="sf-req"> *</span>}</span>
                {usedFields.has(f.name) ? <SvgIcon icon={checkIcon} size="small" className="sf-pal-used" /> : <span className="sf-pal-type">{f.typeAsString}</span>}
              </div>
            ))}
          </Section>
        )}
        {CATALOG.map((g, gi) => {
          const items = g.items.map((it, ii) => ({ it, ii })).filter(({ it }) => match(it.title));
          if (!items.length) return null;
          return (
            <Section key={g.cat} id={g.cat} title={g.cat}>
              <div className="sf-pal-grid">
                {items.map(({ it, ii }) => (
                  <div key={ii} className="sf-pal-tile" draggable title={"Trascina o fai doppio clic: " + it.title}
                    onDragStart={(e) => dnd.start(e, { from: "palette", index: [gi, ii] })} onDragEnd={() => dnd.end()}
                    onDoubleClick={() => onAdd({ from: "palette", index: [gi, ii] })}>
                    <SvgIcon icon={iconFor(it.icon)} size="large" />
                    <span>{it.title}</span>
                  </div>
                ))}
              </div>
            </Section>
          );
        })}
      </div>
    </aside>
  );
}
