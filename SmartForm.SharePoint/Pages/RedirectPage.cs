using System;
using System.Web;
using Microsoft.SharePoint;
using SmartForm.Storage;

namespace SmartForm.Pages
{
    /// <summary>
    /// Thin gateway page : the content types
    /// point their New/Edit/Disp urls here; we resolve the published form for the
    /// list and bounce to form.aspx keeping all original query parameters
    /// (ID, RootFolder, Source, IsDlg, ...). If nothing is published we fall back
    /// to the list's stock forms so the user is never stranded.
    /// Plain Page (no master page) — served directly from _layouts.
    /// </summary>
    public class RedirectPage : System.Web.UI.Page
    {
        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            var web = SPControl.GetContextWeb(Context);
            if (web == null) return;

            Guid listId;
            if (!Guid.TryParse(Request["list"], out listId)) listId = Guid.Empty;

            var mode = (Request["mode"] ?? "new").ToLowerInvariant();

            // explicit target (designer "open runtime" links) wins
            if (listId != Guid.Empty && web.CurrentUser != null)
            {
                var store = new SharePointFormFileStore(web);
                var published = store.GetPublished(listId);
                if (published != null)
                {
                    var qs = HttpUtility.ParseQueryString(Request.QueryString.ToString());
                    qs.Remove("list");
                    qs["list"] = listId.ToString("B");
                    qs["mode"] = mode;
                    Response.Redirect(web.ServerRelativeUrl.TrimEnd('/') +
                        "/_layouts/15/SmartForm/form.aspx?" + qs.ToString(), false);
                    Context.CompleteRequest();
                    return;
                }
            }

            // no form published: emulate ?Source redirect back to the standard form
            var fallback = ResolveStockForm(web, listId, mode);
            if (fallback != null)
            {
                var q = HttpUtility.ParseQueryString(Request.QueryString.ToString());
                q.Remove("list"); q.Remove("mode");
                var url = fallback + (q.Count > 0 ? (fallback.Contains("?") ? "&" : "?") + q : "");
                Response.Redirect(web.Url + "/" + url.TrimStart('/'), false);
                Context.CompleteRequest();
                return;
            }

            Response.Write("<div style='font:16px \"Segoe UI\";padding:40px'>This list has no SmartForm published yet.</div>");
        }

        private string ResolveStockForm(SPWeb web, Guid listId, string mode)
        {
            SPList list = null;
            try { if (listId != Guid.Empty) list = web.Lists[listId]; } catch { }
            if (list == null)
            {
                try { list = SPControl.GetContextList(Context); } catch { }
            }
            if (list == null) return null;

            foreach (SPForm form in list.Forms)
            {
                if (mode == "new" && form.Type == PAGETYPE.NEWFORM) return form.ServerRelativeUrl;
                if (mode == "edit" && form.Type == PAGETYPE.EDITFORM) return form.ServerRelativeUrl;
                if (mode == "display" && form.Type == PAGETYPE.DISPPFORM) return form.ServerRelativeUrl;
            }
            return mode == "new" ? list.DefaultItemFormUrl
                 : mode == "display" ? list.DefaultDisplayFormUrl
                 : list.DefaultEditFormUrl;
        }
    }
}
