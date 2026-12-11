using System;
using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WebControls;
using Newtonsoft.Json;

namespace SmartForm.Pages
{
    /// <summary>
    /// Hosts the web designer (assets/app/smartform.js).
    /// Url: /_layouts/15/SmartForm/designer.aspx?list=GUID&amp;form=ID(optional)
    /// </summary>
    public class DesignerPage : LayoutsPageBase
    {
        protected Guid ListId = Guid.Empty;
        protected string FormId = "";
        protected string Boot = "{}";

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);

            if (SPContext.Current == null || SPContext.Current.Web == null)
            {
                Response.Write("SmartForm designer must be opened from a SharePoint site.");
                Response.End();
                return;
            }

            var web = SPContext.Current.Web;

            if (!Guid.TryParse(Request["list"], out ListId)) ListId = Guid.Empty;
            FormId = Request["form"] ?? "";

            if (ListId == Guid.Empty && web.CurrentList != null)
                ListId = web.CurrentList.ID;

            if (!web.DoesUserHavePermissions(SPBasePermissions.ManageLists))
            {
                Response.Write("<div style='font:16px Segoe UI;padding:40px'>" +
                    "You need \u2018Manage Lists\u2019 permission to design forms. " +
                    "Contact your site administrator.</div>");
                Response.End();
                return;
            }

            string listTitle = "";
            try
            {
                if (ListId != Guid.Empty) listTitle = web.Lists[ListId].Title;
            }
            catch (Exception) { ListId = Guid.Empty; }

            Boot = JsonConvert.SerializeObject(new
            {
                api = SPContext.Current.Web.ServerRelativeUrl.TrimEnd('/') + "/_layouts/15/SmartForm/api.ashx",
                webUrl = web.ServerRelativeUrl,
                listId = ListId == Guid.Empty ? "" : ListId.ToString("B").ToUpperInvariant(),   // "" = all lists page
                listTitle,
                formId = FormId,
                culture = web.CurrentCulture.Name
            });
        }
    }
}
