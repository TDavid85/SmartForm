/* =========================================================================
 * "Le form del sito": landing page of the designer when no list is given.
 * One designer page serves every list of the site (?List={guid}).
 * ========================================================================= */
import * as React from "react";
import { Button } from "@progress/kendo-react-buttons";
import { Input } from "@progress/kendo-react-inputs";
import { Loader } from "@progress/kendo-react-indicators";
import { SvgIcon } from "@progress/kendo-react-common";
import { pencilIcon, searchIcon, globeIcon, listUnorderedIcon, linkIcon } from "@progress/kendo-svg-icons";
import type { IDataService, IFormStore, StoredFormInfo } from "../sp/types";
import { guidOf } from "../sp/spRest";
import { accentStyle } from "../runtime/theme";

interface Row { id: string; title: string; form?: StoredFormInfo; }

export function FormsHome({ ds, store, onOpen }: { ds: IDataService; store: IFormStore; onOpen: (listId: string) => void }) {
  const [rows, setRows] = React.useState<Row[] | null>(null);
  const [err, setErr] = React.useState("");
  const [q, setQ] = React.useState("");

  React.useEffect(() => {
    let live = true;
    (async () => {
      try {
        const [lists, forms] = await Promise.all([ds.getLists(), store.listForms().catch(() => [] as StoredFormInfo[])]);
        const byList = new Map<string, StoredFormInfo>();
        forms.forEach((f) => {
          const k = guidOf(f.listId || "").toLowerCase();
          const prev = byList.get(k);
          if (!prev || (f.published && !prev.published)) byList.set(k, f);
        });
        if (live) setRows(lists.map((l) => ({ id: l.id, title: l.title, form: byList.get(guidOf(l.id).toLowerCase()) })));
      } catch (e: any) { if (live) setErr(e.message); }
    })();
    return () => { live = false; };
  }, [ds, store]);

  if (err) return <div className="sf-designer sf-center"><p className="sf-alert">Impossibile leggere le liste del sito: {err}</p></div>;
  if (!rows) return <div className="sf-designer sf-center"><Loader size="large" type="converging-spinner" /><p>Caricamento delle liste...</p></div>;

  const shown = rows.filter((r) => !q || r.title.toLowerCase().includes(q.toLowerCase()));
  const published = rows.filter((r) => r.form?.published).length;
  const link = (id: string) => {
    const u = new URL(window.location.href);
    u.searchParams.set("List", "{" + guidOf(id) + "}");
    u.hash = "";
    return u.toString();
  };

  return (
    <div className="sf-designer sf-home" style={accentStyle()}>
      <div className="sf-home-head">
        <div className="sf-brand"><span className="sf-logo">F</span><div><strong>Form del sito</strong>
          <small>{rows.length} liste · {published} con form pubblicata</small></div></div>
        <div className="sf-home-search">
          <Input value={q} placeholder="Cerca lista" onChange={(e) => setQ(String(e.value))} />
          <SvgIcon icon={searchIcon} />
        </div>
      </div>
      <div className="sf-home-body">
        {!shown.length && <p className="sf-muted">Nessuna lista trovata.</p>}
        <div className="sf-home-grid">
          {shown.map((r) => (
            <div key={r.id} className="sf-home-card">
              <div className="sf-home-card-top">
                <SvgIcon icon={listUnorderedIcon} size="large" />
                <div>
                  <strong>{r.title}</strong>
                  <small>{r.form ? (r.form.published ? <span className="sf-pub">● Form pubblicata</span> : "Bozza non pubblicata") : "Form standard di SharePoint"}
                    {r.form?.modified && <> · {new Date(r.form.modified).toLocaleDateString()}</>}</small>
                </div>
              </div>
              <div className="sf-home-card-actions">
                <Button themeColor="primary" svgIcon={r.form ? pencilIcon : globeIcon} onClick={() => onOpen(r.id)}>
                  {r.form ? "Modifica form" : "Crea form"}
                </Button>
                <Button fillMode="flat" svgIcon={linkIcon} title="Copia il link diretto al designer di questa lista"
                  onClick={() => { try { navigator.clipboard.writeText(link(r.id)); } catch { /* old browser */ } }}>Link</Button>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
