<%@ Assembly Name="SmartForm.SharePoint, Version=1.0.0.0, Culture=neutral, PublicKeyToken=__SF_KEY_TOKEN__" %>
<%@ Page Language="C#" Inherits="SmartForm.Pages.DesignerPage" MasterPageFile="~masterurl/default.master" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%--
    SmartForm designer (React 18 + KendoReact Free).
    designer.aspx?list={GUID} opens one list; without ?list= it shows every list of the site.
--%>
<asp:Content ContentPlaceHolderID="PlaceHolderAdditionalPageHead" runat="server">
    <meta name="robots" content="noindex,nofollow" />
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
    <link rel="stylesheet" type="text/css" href="/_layouts/15/SmartForm/assets/app/smartform.css?v=2.1.0" />
    <style type="text/css">
        /* full-height designer inside the SharePoint chrome */
        #sf-designer { height: calc(100vh - 170px); min-height: 640px; margin: 0 -20px; }
        #s4-titlerow { display: none !important; }
    </style>
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderPageTitle" runat="server">SmartForm Designer</asp:Content>
<asp:Content ContentPlaceHolderID="PlaceHolderPageTitleInTitleArea" runat="server">SmartForm Designer</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderMain" runat="server">
    <div id="sf-boot" style="display:none"><%= System.Web.HttpUtility.HtmlEncode(Boot) %></div>
    <div id="sf-designer"></div>
    <SharePoint:FormDigest runat="server" />
    <script type="text/javascript" src="/_layouts/15/SmartForm/assets/app/smartform.js?v=2.1.0"></script>
    <script type="text/javascript">
        (function () {
            var boot = JSON.parse(document.getElementById('sf-boot').textContent || '{}');
            SmartForm.mountDesigner(document.getElementById('sf-designer'), {
                webUrl: boot.webUrl, listId: boot.listId, formId: boot.formId || undefined,
                storage: 'ashx', apiUrl: boot.api,
                onClose: function () { history.length > 1 ? history.back() : (location.href = boot.webUrl || '/'); }
            });
        })();
    </script>
</asp:Content>
