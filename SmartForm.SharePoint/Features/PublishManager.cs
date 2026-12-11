using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using Microsoft.SharePoint;
using Newtonsoft.Json.Linq;
using SmartForm.Core.Compiler;
using SmartForm.Storage;

namespace SmartForm.Features
{
    /// <summary>
    /// Publish = compile the design and take over the list's New/Edit/Display forms
    /// by pointing the list content types to redirect.aspx (the original urls are
    /// stored as a backup inside the form file so Unpublish can restore them).
    /// </summary>
    public class PublishManager
    {
        private const string RedirectPage = "/_layouts/15/SmartForm/redirect.aspx";
        private const string OriginalUrlsKey = "originalFormUrls";

        private readonly SPWeb _web;
        private readonly SharePointFormFileStore _store;

        public PublishManager(SPWeb web, SharePointFormFileStore store)
        {
            _web = web;
            _store = store;
        }

        public JObject Publish(string formId)
        {
            var stored = _store.GetById(formId)
                ?? throw new HttpException(404, "Form not found.");
            var design = JObject.Parse(_store.ReadDesign(stored.ServerRelativeUrl));

            var spList = stored.ListId.TryGetList(_web)
                ?? throw new HttpException(404, "Target list no longer exists.");

            // 1) compile, passing the live schema for binding validation
            var schema = spList.Fields.Cast<SPField>()
                .Where(f => !string.IsNullOrEmpty(f.InternalName))
                .GroupBy(f => f.InternalName, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => ApiFieldFamily(g.First()),
                    StringComparer.OrdinalIgnoreCase);

            var compiler = new JsonFormCompiler();
            var compiled = compiler.Compile(design, schema);

            // ensure settings carry identity for the runtime page
            var meta = (JObject)compiled["meta"] ?? new JObject();
            meta["id"] = stored.Id;
            meta["listId"] = spList.ID.ToString("B").ToUpperInvariant();
            meta["webUrl"] = _web.ServerRelativeUrl;
            compiled["meta"] = meta;

            // 2) backup original form urls once
            var originals = ReadOriginalUrls(design) ?? CaptureOriginalUrls(spList);
            if (design["meta"] is JObject m)
                m["published"] = true;
            design["original"] = originals;

            // 3) persist everything: design + compiled payload + published flag + url backup
            design["compiled"] = compiled;
            _store.SaveDocument(stored, design, true);

            // 4) redirect the list's content types to our pages
            var baseUrl = _web.ServerRelativeUrl.TrimEnd('/') + RedirectPage
                + "?list=" + spList.ID.ToString("B");
            foreach (SPContentType ct in spList.ContentTypes)
            {
                ct.NewFormUrl = baseUrl + "&mode=new";
                ct.EditFormUrl = baseUrl + "&mode=edit";
                ct.DisplayFormUrl = baseUrl + "&mode=display";
                ct.Update(true);
            }

            // 5) the list itself may be opened through its default forms
            _web.Update();

            return new JObject
            {
                ["published"] = true,
                ["id"] = stored.Id,
                ["list"] = spList.Title,
                ["forms"] = new JArray(
                    _web.ServerRelativeUrl.TrimEnd('/') + RedirectPage + "&mode=new",
                    _web.ServerRelativeUrl.TrimEnd('/') + RedirectPage + "&mode=edit",
                    _web.ServerRelativeUrl.TrimEnd('/') + RedirectPage + "&mode=display")
            };
        }

        public void Unpublish(Guid listId)
        {
            var spList = listId.TryGetList(_web)
                ?? throw new HttpException(404, "List not found.");
            var published = _store.GetPublished(listId)
                ?? throw new HttpException(404, "This list has no published form.");

            var design = JObject.Parse(_store.ReadDesign(published.ServerRelativeUrl));
            var originals = ReadOriginalUrls(design);

            foreach (SPContentType ct in spList.ContentTypes)
            {
                ct.NewFormUrl = Original(spList, ct, originals, "new", "NewForm.aspx");
                ct.EditFormUrl = Original(spList, ct, originals, "edit", "EditForm.aspx");
                ct.DisplayFormUrl = Original(spList, ct, originals, "display", "DispForm.aspx");
                ct.Update(true);
            }

            if (design["meta"] is JObject m) m["published"] = false;
            design.Remove("compiled");
            _store.Save(design.ToString(Newtonsoft.Json.Formatting.None), published.Id);
        }

        /// <summary>Runtime lookup: compiled payload for form.aspx.</summary>
        public JObject ResolvePublished(Guid listId)
        {
            var published = _store.GetPublished(listId);
            if (published == null) return null;
            var design = JObject.Parse(_store.ReadDesign(published.ServerRelativeUrl));
            return design["compiled"] as JObject;
        }

        // ------------------------------------------------------------------

        private static string ApiFieldFamily(SPField f)
        {
            // reuse the same mapping as the schema endpoint
            return Services.SharePointFieldTypeMapper.Map(f).ToString();
        }


        private static JObject CaptureOriginalUrls(SPList list)
        {
            var o = new JObject();
            foreach (SPForm form in list.Forms)
            {
                string key = null;
                switch (form.Type)
                {
                    case PAGETYPE.NEWFORM: key = "new"; break;
                    case PAGETYPE.EDITFORM: key = "edit"; break;
                    case PAGETYPE.DISPPFORM: key = "display"; break;
                }
                if (key != null) o[key] = form.ServerRelativeUrl;
            }
            return o;
        }

        private static JObject ReadOriginalUrls(JObject design)
        {
            return design["original"] as JObject;
        }

        private static string Original(SPList list, SPContentType ct, JObject originals,
            string mode, string fallback)
        {
            var val = originals?[mode] as string;
            if (!string.IsNullOrEmpty(val)) return val;
            // classic relative form url of the list as safety net
            var url = list.RootFolder.ServerRelativeUrl + "/" + fallback;
            return url.TrimStart('/');
        }
    }

    internal static class ListExtensions
    {
        public static SPList TryGetList(this Guid id, SPWeb web)
        {
            try { return id != Guid.Empty ? web.Lists[id] : null; }
            catch (ArgumentException) { return null; }
        }
    }
}
