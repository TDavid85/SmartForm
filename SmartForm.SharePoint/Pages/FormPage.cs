using System;
using System.Collections.Generic;
using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using SmartForm.Core.Compiler;
using SmartForm.Features;
using SmartForm.Services;
using SmartForm.Storage;

namespace SmartForm.Pages
{
    /// <summary>
    /// Renders a published SmartForm for a list item.
    /// Url: /_layouts/15/SmartForm/form.aspx?list=GUID&amp;mode=new|edit|display&amp;ID=42
    /// The designer reuses this page in preview mode (?preview=FORMID).
    /// </summary>
    public class FormPage : LayoutsPageBase
    {
        protected Guid ListId = Guid.Empty;
        protected int ItemId;
        protected string Mode = "new";
        protected string Boot = "{}";
        protected string StartupError;

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            var web = SPContext.Current != null ? SPContext.Current.Web : null;
            if (web == null) { StartupError = "SharePoint context required."; return; }

            Guid.TryParse(Request["list"], out ListId);
            int.TryParse(Request["ID"], out ItemId);
            Mode = (Request["mode"] ?? "new").ToLowerInvariant();
            if (Mode != "edit" && Mode != "display") Mode = "new";
            var previewId = Request["preview"];

            var store = new SharePointFormFileStore(web);
            object runtime;
            try
            {
                runtime = !string.IsNullOrEmpty(previewId)
                    ? LoadPreview(store, previewId, Mode)
                    : LoadPublished(store, ListId, Mode);
            }
            catch (Exception ex)
            {
                StartupError = HttpUtility.HtmlEncode(ex.GetBaseException().Message);
                return;
            }

            SPList list = null;
            try { if (ListId != Guid.Empty) list = web.Lists[ListId]; }
            catch { }

            Boot = JsonConvert.SerializeObject(new
            {
                api = web.ServerRelativeUrl.TrimEnd('/') + "/_layouts/15/SmartForm/api.ashx",
                webUrl = web.ServerRelativeUrl,
                listId = ListId.ToString("B").ToUpperInvariant(),
                listTitle = list != null ? list.Title : "",
                itemId = ItemId,
                mode = Mode,
                preview = !string.IsNullOrEmpty(previewId),
                form = runtime,
                culture = web.CurrentCulture.Name,
                user = new
                {
                    id = web.CurrentUser.ID,
                    name = web.CurrentUser.Name,
                    email = web.CurrentUser.Email
                }
            });
        }

        // ------------------------------------------------------------------

        private static object LoadPublished(SharePointFormFileStore store, Guid listId, string mode)
        {
            var published = store.GetPublished(listId)
                ?? throw new HttpException(404, "No published form found for this list.");
            var doc = JObject.Parse(store.ReadDesign(published.ServerRelativeUrl));
            var compiled = doc["compiled"] as JObject
                ?? throw new HttpException(409, "The published form has no compiled payload. Open the designer and publish again.");
            return PickView(compiled, mode);
        }

        /// <summary>
        /// Preview of an unpublished draft: compile on the fly, never persist.
        /// Requires the same "Manage Lists" right as the designer.
        /// </summary>
        private static object LoadPreview(SharePointFormFileStore store, string id, string mode)
        {
            var stored = store.GetById(id)
                ?? throw new HttpException(404, "Form not found.");
            if (!store.Web.DoesUserHavePermissions(SPBasePermissions.ManageLists))
                throw new HttpException(403, "Only list managers can preview drafts.");

            var doc = JObject.Parse(store.ReadDesign(stored.ServerRelativeUrl));

            var schema = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var spList = stored.ListId.TryGetList(store.Web);
            if (spList != null)
                foreach (SPField f in spList.Fields)
                    if (!string.IsNullOrEmpty(f.InternalName) && !schema.ContainsKey(f.InternalName))
                        schema[f.InternalName] = SharePointFieldTypeMapper.Map(f).ToString();

            var compiled = new JsonFormCompiler().Compile(doc, schema);
            return PickView(compiled, mode);
        }

        private static object PickView(JObject compiled, string mode)
        {
            var view = compiled["views"]?[mode] as JObject;
            if (view == null)
                view = compiled["views"]?["new"] as JObject
                       ?? new JObject { ["root"] = new JArray(), ["fields"] = new JObject() };
            return new
            {
                settings = compiled["settings"],
                view,
                schema = (string)compiled["schema"]
            };
        }
    }
}
