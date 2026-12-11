using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.SharePoint;
using Newtonsoft.Json.Linq;
using SmartForm.Core;
using SmartForm.Core.Storage;

namespace SmartForm.Storage
{
    /// <summary>
    /// Stores every form as a single .json file inside the "SmartForm Designs"
    /// document library of the current web (auto-created on first use).
    /// Library columns: SFId, SFName, SFListId, SFListTitle, SFPublished.
    /// </summary>
    public class SharePointFormFileStore : IFormStorage
    {
        public const string LibraryTitle = "SmartForm Designs";
        public const string IdCol = "SFId";
        public const string NameCol = "SFName";
        public const string ListIdCol = "SFListId";
        public const string ListTitleCol = "SFListTitle";
        public const string PublishedCol = "SFPublished";

        private readonly SPWeb _web;

        public SharePointFormFileStore(SPWeb web)
        {
            _web = web;
        }

        /// <summary>The web this store operates on.</summary>
        public SPWeb Web { get { return _web; } }

        // ------------------------------------------------------------------

        public SPList EnsureLibrary()
        {
            var list = _web.Lists.TryGetList(LibraryTitle);
            if (list != null) return list;

            list = _web.Lists.Add(LibraryTitle, "Forms designed with SmartForm.",
                SPListTemplateType.DocumentLibrary);
            list.OnQuickLaunch = false;
            list.EnableVersioning = true;
            list.Update();

            if (list.RootFolder.ServerRelativeUrl.IndexOf(' ') >= 0)
            {
                try
                {
                    list.RootFolder.MoveTo("SmartFormDesigns");
                    list.Update();
                }
                catch (SPException) { /* friendly url clash: keep default */ }
            }

            AddText(list, IdCol, false);
            AddText(list, NameCol, false);
            AddText(list, ListIdCol, false);
            AddText(list, ListTitleCol, false);
            list.Fields.Add(PublishedCol, SPFieldType.Boolean, true);
            list.Update();

            // hide helper columns from default views
            foreach (var internalName in new[] { IdCol, NameCol, ListIdCol, ListTitleCol, PublishedCol })
            {
                var f = list.Fields.TryGetFieldByInternalName(internalName);
                if (f != null)
                {
                    f.Hidden = true;
                    f.Update(true);
                }
            }
            list.Update();
            return list;
        }

        private static void AddText(SPList list, string name, bool required)
        {
            if (list.Fields.TryGetFieldByInternalName(name) != null) return;
            list.Fields.Add(name, SPFieldType.Text, required);
        }

        // ------------------------------------------------------------------

        public IList<StoredForm> GetForms()
        {
            var list = EnsureLibrary();
            var query = new SPQuery
            {
                ViewAttributes = "Scope='RecursiveAll'",
                Query = "<OrderBy><FieldRef Name='Modified' Ascending='FALSE'/></OrderBy>",
                RowLimit = 500
            };
            return list.GetItems(query).Cast<SPListItem>()
                .Select(ToStored)
                .Where(x => x != null)
                .ToList();
        }

        public IList<StoredForm> GetFormsForList(Guid listId)
        {
            var list = EnsureLibrary();
            var query = new SPQuery
            {
                ViewAttributes = "Scope='RecursiveAll'",
                Query = "<Where>" +
                    "<Eq><FieldRef Name='" + ListIdCol + "'/><Value Type='Text'>" +
                    listId.ToString("B").ToUpperInvariant() + "</Value></Eq>" +
                    "</Where><OrderBy><FieldRef Name='SFPublished' Ascending='FALSE'/></OrderBy>",
                RowLimit = 100
            };
            return list.GetItems(query).Cast<SPListItem>().Select(ToStored)
                .Where(x => x != null).ToList();
        }

        public StoredForm GetPublished(Guid listId)
        {
            return GetFormsForList(listId).FirstOrDefault(f => f.Published);
        }

        public StoredForm GetById(string id)
        {
            var list = EnsureLibrary();
            var query = new SPQuery
            {
                ViewAttributes = "Scope='RecursiveAll'",
                Query = "<Where>" +
                    "<Eq><FieldRef Name='" + IdCol + "'/><Value Type='Text'>" +
                    SPHttpUtility.XmlEncode(id) + "</Value></Eq></Where>"
            };
            return list.GetItems(query).Cast<SPListItem>()
                .Select(ToStored).FirstOrDefault(x => x != null &&
                    string.Equals(x.Id, id, StringComparison.OrdinalIgnoreCase));
        }

        public string ReadDesign(string serverRelativeUrl)
        {
            var file = _web.GetFile(serverRelativeUrl);
            if (!file.Exists) return null;
            using (var s = file.OpenBinaryStream())
            using (var r = new StreamReader(s, Encoding.UTF8))
            {
                return r.ReadToEnd();
            }
        }

        /// <summary>
        /// Saves the design document. When a compiled section already exists and the
        /// design is being re-saved, the old compiled payload is dropped (form becomes
        /// "draft" until it is published again).
        /// </summary>
        public StoredForm Save(string designJson, string existingId)
        {
            var list = EnsureLibrary();
            var doc = JObject.Parse(designJson);
            var meta = doc["meta"] as JObject ?? new JObject();

            var id = (string)meta["id"];
            if (string.IsNullOrEmpty(id)) id = existingId;
            if (string.IsNullOrEmpty(id)) id = Guid.NewGuid().ToString();
            meta["id"] = id;
            meta["modified"] = DateTime.UtcNow.ToString("o");

            var name = (string)meta["name"];
            if (string.IsNullOrEmpty(name)) name = "Untitled form";
            var listId = ParseGuid((string)meta["listId"]);
            var listTitle = (string)meta["listTitle"] ?? "";

            var doc2 = (JObject)doc.DeepClone();
            doc2["meta"] = meta;
            // design save never keeps stale compiled content
            doc2.Remove("compiled");
            meta["published"] = false;

            var url = list.RootFolder.ServerRelativeUrl + "/" + Sanitize(name) + "." + id.Substring(0, 8) + ".json";
            var bytes = Encoding.UTF8.GetBytes(doc2.ToString(Newtonsoft.Json.Formatting.None));

            SPFile file;
            var existing = list.Items.Cast<SPListItem>()
                .FirstOrDefault(i => (string)i[IdCol] == id);

            if (existing != null &&
                string.Equals(existing.ServerRelativeUrl, url, StringComparison.OrdinalIgnoreCase))
            {
                // in place update
                file = _web.GetFile(existing.ServerRelativeUrl);
                file.SaveBinary(bytes);
            }
            else
            {
                // new form, or renamed (url changed): add new file, drop the old one
                file = list.RootFolder.Files.Add(
                    url.Substring(url.LastIndexOf('/') + 1), bytes, true);
                if (existing != null)
                {
                    try { existing.DeleteListItem(); } catch (SPException) { }
                }
            }

            var item = file.Item;
            item[IdCol] = id;
            item[NameCol] = name;
            item[ListIdCol] = listId.ToString("B").ToUpperInvariant();
            item[ListTitleCol] = listTitle;
            item[PublishedCol] = false;
            item.Update();

            return new StoredForm
            {
                Id = id,
                Name = name,
                Description = (string)meta["description"],
                ListId = listId,
                ListTitle = listTitle,
                Published = false,
                Modified = DateTime.UtcNow,
                ServerRelativeUrl = item.ServerRelativeUrl
            };
        }

        public void Delete(string id)
        {
            var stored = GetById(id);
            if (stored == null) return;
            var item = _web.GetListItem(stored.ServerRelativeUrl);
            item.DeleteListItem();
        }

        /// <summary>
        /// Writes the full design document back to the library (merging compiled
        /// payload / published flag / original form urls) and syncs the columns.
        /// </summary>
        public void SaveDocument(StoredForm stored, Newtonsoft.Json.Linq.JObject document, bool published)
        {
            if (document["meta"] is Newtonsoft.Json.Linq.JObject m) m["published"] = published;
            var file = _web.GetFile(stored.ServerRelativeUrl);
            if (!file.Exists)
                throw new InvalidOperationException("Form file is missing: " + stored.ServerRelativeUrl);
            file.SaveBinary(Encoding.UTF8.GetBytes(
                document.ToString(Newtonsoft.Json.Formatting.None)));

            var item = file.Item;
            item[PublishedCol] = published;
            item.Update();
        }

        // ------------------------------------------------------------------

        private StoredForm ToStored(SPListItem item)
        {
            try
            {
                var id = item[IdCol] as string;
                if (string.IsNullOrEmpty(id)) return null;
                return new StoredForm
                {
                    Id = id,
                    Name = item[NameCol] as string ?? item.Name,
                    ListId = ParseGuid(item[ListIdCol] as string),
                    ListTitle = item[ListTitleCol] as string ?? "",
                    Published = Convert.ToBoolean(item[PublishedCol] ?? false),
                    Modified = (DateTime)(item["Modified"] ?? DateTime.MinValue),
                    ServerRelativeUrl = item.ServerRelativeUrl
                };
            }
            catch
            {
                return null; // library just migrated / old file: ignore
            }
        }

        private static Guid ParseGuid(string s)
        {
            Guid g;
            return Guid.TryParse(s, out g) ? g : Guid.Empty;
        }

        private static string Sanitize(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder();
            foreach (var c in name)
            {
                if (Array.IndexOf(invalid, c) >= 0 || c == '.' || c == '#') sb.Append('_');
                else if (char.IsLetterOrDigit(c) || c == ' ' || c == '-' || c == '_') sb.Append(c);
            }
            var s = sb.ToString().Trim();
            return string.IsNullOrEmpty(s) ? "form" : (s.Length > 60 ? s.Substring(0, 60) : s);
        }
    }
}
