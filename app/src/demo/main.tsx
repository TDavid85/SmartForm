/* Local dev page (npm run dev): designer + runtime on the in-browser mock. */
import { mountDesigner, mountForm, unmount } from "../index";
import { MOCK_LIST_ID } from "../sp/mock";

const root = document.getElementById("root")!;
const bar = document.createElement("div");
bar.className = "sf-demo-bar";
bar.innerHTML = `<b>SmartForm · demo locale</b>
  <button data-v="designer">Designer</button><button data-v="new">Form: Nuovo</button>
  <button data-v="edit">Form: Modifica #1</button><button data-v="display">Form: Visualizza #1</button>`;
document.body.insertBefore(bar, root);

function show(v: string) {
  unmount(root);
  root.innerHTML = "";
  if (v === "designer") mountDesigner(root, { listId: MOCK_LIST_ID, storage: "mock", culture: "it-IT" });
  else mountForm(root, { listId: MOCK_LIST_ID, storage: "mock", culture: "it-IT", mode: v as any, itemId: v === "new" ? 0 : 1, onClose: (r) => alert(r.saved ? "Salvato (id " + r.itemId + ")" : "Chiuso") });
  bar.querySelectorAll("button").forEach((b) => b.classList.toggle("on", b.dataset.v === v));
  location.hash = v;
}
bar.addEventListener("click", (e) => { const v = (e.target as HTMLElement).dataset.v; if (v) show(v); });
show(location.hash.slice(1) || "designer");
