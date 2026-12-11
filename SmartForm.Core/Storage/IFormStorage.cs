using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace SmartForm.Core.Storage
{
    /// <summary>Lightweight descriptor of a stored form (one file per form).</summary>
    public class StoredForm
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public string Description { get; set; }
        public Guid ListId { get; set; }
        public string ListTitle { get; set; }
        public bool Published { get; set; }
        public DateTime Modified { get; set; }
        /// <summary>Server relative url of the design file inside the forms library.</summary>
        public string ServerRelativeUrl { get; set; }
    }

    /// <summary>
    /// Persistence contract implemented by the SharePoint file store.
    /// A form is a single JSON document.
    /// </summary>
    public interface IFormStorage
    {
        /// <summary>All forms stored for the current web, newest first.</summary>
        IList<StoredForm> GetForms();

        /// <summary>The published form bound to a list, or null.</summary>
        StoredForm GetPublished(Guid listId);

        /// <summary>All forms bound to a list (published first).</summary>
        IList<StoredForm> GetFormsForList(Guid listId);

        StoredForm GetById(string id);

        /// <summary>Returns the full design JSON, or null when missing.</summary>
        string ReadDesign(string serverRelativeUrl);

        /// <summary>Creates/updates the design file; returns its url.</summary>
        StoredForm Save(string designJson, string existingId);

        void Delete(string id);

        /// <summary>Writes the full document (design + compiled + flags) back to the store.</summary>
        void SaveDocument(StoredForm stored, JObject document, bool published);
    }
}
