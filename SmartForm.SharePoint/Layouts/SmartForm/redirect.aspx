<%@ Assembly Name="SmartForm.SharePoint, Version=1.0.0.0, Culture=neutral, PublicKeyToken=__SF_KEY_TOKEN__" %>
<%@ Page Language="C#" Inherits="SmartForm.Pages.RedirectPage" %>
<!DOCTYPE html>
<html>
<head>
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
    <title>Redirecting to SmartForm...</title>
</head>
<body style="font-family:'Segoe UI',Tahoma,sans-serif;color:#0072c6">
    <div style="margin:120px auto 0;text-align:center;width:100%">
        <img src="/_layouts/15/SmartForm/images/spinner.gif" alt="" width="24" height="24" />
        <span style="font-size:20px">Please wait...</span>
    </div>
    <script type="text/javascript">
        // if opened inside the classic dialog frame, keep the dialog and swap its location
        if (window.top !== window.self) { try { window.top.location = window.location.href.replace('/redirect.aspx', '/form.aspx'); } catch (e) { } }
    </script>
</body>
</html>
