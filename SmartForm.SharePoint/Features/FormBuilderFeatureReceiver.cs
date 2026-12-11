using System;
using Microsoft.SharePoint;

namespace SmartForm.Features
{
    /// <summary>
    /// Activates on Site scope: pre-creates the "SmartForm Designs" library so the
    /// first designer session is fast and permissions can be set up front.
    /// </summary>
    public class FormBuilderFeatureReceiver : SPFeatureReceiver
    {
        /// <summary>The feature is Site scoped: its parent is an SPSite (root web), not an SPWeb.</summary>
        private static SPWeb ParentWeb(SPFeatureReceiverProperties properties)
        {
            var site = properties.Feature.Parent as SPSite;
            return site != null ? site.RootWeb : properties.Feature.Parent as SPWeb;
        }

        public override void FeatureActivated(SPFeatureReceiverProperties properties)
        {
            var web = ParentWeb(properties);
            if (web == null) return;

            web.AllowUnsafeUpdates = true;
            try
            {
                new Storage.SharePointFormFileStore(web).EnsureLibrary();
            }
            finally
            {
                web.AllowUnsafeUpdates = false;
            }
        }

        public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
        {
            // Restore list forms of every published form, then leave the library
            // in place (users may still want their designs).
            var web = ParentWeb(properties);
            if (web == null) return;

            var store = new Storage.SharePointFormFileStore(web);
            web.AllowUnsafeUpdates = true;
            try
            {
                var manager = new PublishManager(web, store);
                foreach (var form in store.GetForms())
                {
                    if (!form.Published || form.ListId == Guid.Empty) continue;
                    try { manager.Unpublish(form.ListId); }
                    catch (Exception) { /* list may be gone */ }
                }
            }
            finally
            {
                web.AllowUnsafeUpdates = false;
            }
        }

        public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeAction,
            System.Collections.Generic.IDictionary<string, string> properties2) { }

        public override void FeatureDeactivated(SPFeatureReceiverProperties properties) { }
    }
}
