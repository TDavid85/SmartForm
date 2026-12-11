/* Runtime host: resolves the published form of a list and renders it. */
import * as React from "react";
import { Loader } from "@progress/kendo-react-indicators";
import type { FormDocument, ViewName } from "./model/schema";
import type { IDataService, IFormStore } from "./sp/types";
import { FormRenderer } from "./runtime/FormRenderer";

export interface FormHostProps {
  ds: IDataService;
  store: IFormStore;
  listId: string;
  mode?: ViewName;
  itemId?: number;
  /** Optional inline document (skips the store). */
  doc?: FormDocument;
  onClose?: (r: { saved: boolean; itemId?: number }) => void;
}

export function FormHost(p: FormHostProps) {
  const [doc, setDoc] = React.useState<FormDocument | null | undefined>(p.doc);
  const [err, setErr] = React.useState("");
  const [state, setState] = React.useState({ mode: p.mode || (p.itemId ? "edit" : "new") as ViewName, itemId: p.itemId || 0 });

  React.useEffect(() => {
    if (p.doc) return;
    let live = true;
    p.store.loadPublished(p.listId)
      .then((d) => live && setDoc(d))
      .catch((e) => live && setErr(e.message));
    return () => { live = false; };
  }, [p.store, p.listId, p.doc]);

  if (err) return <div className="sf-alert">SmartForm: {err}</div>;
  if (doc === undefined) return <div className="sf-loading"><Loader type="converging-spinner" /> Caricamento form...</div>;
  if (doc === null) return <div className="sf-alert">Nessuna form pubblicata per questa lista. Aprire il designer e pubblicare una form.</div>;
  return (
    <FormRenderer key={state.mode + state.itemId} doc={doc} mode={state.mode} itemId={state.itemId} ds={p.ds} listId={p.listId}
      onClose={p.onClose} onEdit={(id) => setState({ mode: "edit", itemId: id })} />
  );
}
