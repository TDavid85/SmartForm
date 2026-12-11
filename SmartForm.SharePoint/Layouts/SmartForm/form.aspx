<%@ Assembly Name="SmartForm.SharePoint, Version=1.0.0.0, Culture=neutral, PublicKeyToken=__SF_KEY_TOKEN__" %>
<%@ Page Language="C#" Inherits="SmartForm.Pages.FormPage" MasterPageFile="~masterurl/default.master" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%--
    SmartForm runtime (React 18 + KendoReact Free). Target of redirect.aspx for the
    New/Edit/Display forms of lists with a published form.
--%>
<asp:Content ContentPlaceHolderID="PlaceHolderAdditionalPageHead" runat="server">
    <meta name="robots" content="noindex,nofollow" />
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
    <link rel="stylesheet" type="text/css" href="/_layouts/15/SmartForm/assets/app/smartform.css?v=2.1.0" />
    <style type="text/css">#sf-form { max-width: 980px; padding: 8px 0 32px; }</style>
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderPageTitle" runat="server">
    <asp:Literal ID="TitleLiteral" runat="server" Text="Form" />
</asp:Content>

<asp:Content ContentPlaceHolderID="PlaceHolderMain" runat="server">
    <div id="sf-boot" style="display:none"><%= System.Web.HttpUtility.HtmlEncode(Boot) %></div>
    <% if (StartupError != null) { %>
        <div style="padding:16px;border-left:4px solid #ca5010;background:#fff4ce">
            <h2>SmartForm</h2><p><%= StartupError %></p><p><a href="javascript:history.back()">Indietro</a></p>
        </div>
    <% } else { %>
        <div id="sf-form"></div>
    <% } %>
    <SharePoint:FormDigest runat="server" />
    <% if (StartupError == null) { %>
    <script type="text/javascript" src="/_layouts/15/SmartForm/assets/app/smartform.js?v=2.1.0"></script>
    <script type="text/javascript">
        (function () {
            var boot = JSON.parse(document.getElementById('sf-boot').textContent || '{}');
            SmartForm.mountForm(document.getElementById('sf-form'), {
                webUrl: boot.webUrl, listId: boot.listId, mode: boot.mode, itemId: boot.itemId || 0,
                storage: 'ashx', apiUrl: boot.api, culture: boot.culture
                // onClose omitted: the renderer honours ?Source=, then the form settings (close/redirect/stay)
            });
        })();
    </script>
    <% } %>
</asp:Content>
