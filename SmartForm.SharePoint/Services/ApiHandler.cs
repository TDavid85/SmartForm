using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Web;
using Microsoft.SharePoint;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using SmartForm.Core;
using SmartForm.Core.Compiler;
using SmartForm.Core.Storage;
using SmartForm.Features;
using SmartForm.Storage;

namespace SmartForm.Services
{
    /// <summary>
    /// Single REST endpoint for the designer and the runtime page.
    /// Mounted at /_layouts/15/SmartForm/api.ashx (declared in api.ashx).
    ///
    ///  GET  api.ashx?action=forms&list=GUID      designer: forms of a list (+ library summary)
    ///  GET  api.ashx?action=form&id=GUID         designer: full document (design + compiled)
    ///  GET  api.ashx?action=runtime&list=GUID    runtime : published compiled payload
    ///  POST api.ashx?action=save                 body: design document            -> meta
    ///  POST api.ashx?action=publish              body: { "id": "..." }            -> status
    ///  POST api.ashx?action=unpublish            body: { "list": "GUID" }         -> status
    /// </summary>
    public class ApiHandler : IHttpHandler, System.Web.SessionState.IRequiresSessionState
    {
        public bool IsReusable { get { return false; } }

        public void ProcessRequest(HttpContext context)
        {
            var response = context.Response;
            response.ContentType = "application/json; charset=utf-8";
            response.TrySkipIisCustomErrors = true;

            try
            {
                var web = SPContext.Current != null && SPContext.Current.Web != null
                    ? SPContext.Current.Web
                    : SPControl.GetContextWeb(context);
                if (web == null) throw new HttpException(400, "SharePoint context required.");

                // the digest was validated for writes; AllowUnsafeUpdates covers both GET
                // (EnsureLibrary may create the forms library on first use) and POST paths.
                var unsafePrev = web.AllowUnsafeUpdates;
                web.AllowUnsafeUpdates = true;
                try
                {
                    var action = (context.Request["action"] ?? "").ToLowerInvariant();

                    // all write actions must carry a valid form digest (same-origin protection)
                    bool isWrite = action == "save" || action == "publish" || action == "unpublish";
                    if (isWrite && !SPUtility.ValidateFormDigest())
                        throw new HttpException(403, "Invalid or missing request digest.");

                    switch (action)
                    {
                        case "forms":    GetForms(context, web); break;
                        case "form":     GetForm(context, web); break;
                        case "runtime":  GetRuntime(context, web); break;
                        case "save":     SaveForm(context, web); break;
                        case "publish":  PublishForm(context, web); break;
                        case "unpublish": UnpublishForm(context, web); break;
                        default: throw new HttpException(400, "Unknown action.");
                    }
                }
                finally
                {
                    web.AllowUnsafeUpdates = unsafePrev;
                }
            }
            catch (FormCompilationException fce)
            {
                WriteError(response, 422, fce.Message, fce.Errors);
            }
            catch (HttpException he)
            {
                WriteError(response, he.GetHttpCode(), he.Message, null);
            }
            catch (UnauthorizedAccessException ua)
            {
                WriteError(response, 403, ua.Message, null);
            }
            catch (Exception ex)
            {
                WriteError(response, 500, ex.GetBaseException().Message, null);
            }
        }

        // ---------------------------------------------------------------- GET

        private void GetForms(HttpContext ctx, SPWeb web)
        {
            RequireViewContext(web);
            var listId = GetListId(ctx, web);
            var store = new SharePointFormFileStore(web);
            var forms = listId == Guid.Empty ? store.GetForms() : store.GetFormsForList(listId);
            WriteJson(ctx.Response, new
            {
                forms = forms.Select(f => new
                {
                    id = f.Id, name = f.Name, published = f.Published,
                    listId = f.ListId.ToString(), listTitle = f.ListTitle,
                    modified = f.Modified.ToString("s")
                }),
                library = web.Url + "/" + Uri.EscapeUriString(
                    store.EnsureLibrary().RootFolder.ServerRelativeUrl.TrimStart('/'))
            });
        }

        private void GetForm(HttpContext ctx, SPWeb web)
        {
            var id = ctx.Request["id"];
            if (string.IsNullOrEmpty(id)) throw new HttpException(400, "id required");
            var store = new SharePointFormFileStore(web);
            var stored = store.GetById(id);
            RequireEditList(web, stored == null ? Guid.Empty : stored.ListId);
            var json = stored == null ? null : store.ReadDesign(stored.ServerRelativeUrl);
            if (json == null) throw new HttpException(404, "Form not found.");
            ctx.Response.Write(json);
        }

        /// <summary>Used by form.aspx: returns the published compiled payload + list info.</summary>
        private void GetRuntime(HttpContext ctx, SPWeb web)
        {
            var listId = GetListId(ctx, web);
            var store = new SharePointFormFileStore(web);
            var published = store.GetPublished(listId);
            if (published == null) throw new HttpException(404, "This list has no published form.");
            var design = JObject.Parse(store.ReadDesign(published.ServerRelativeUrl));
            var compiled = design["compiled"] as JObject;
            if (compiled == null) throw new HttpException(409, "Published form has no compiled payload.");

            var metaListId = ParseGuid((string)design["meta"]?["listId"]);
            if (metaListId == Guid.Empty) metaListId = listId;
            var spList = metaListId.TryGetList(web);
            RequireReadList(web, spList);

            WriteJson(ctx.Response, new
            {
                form = compiled,
                list = new
                {
                    id = spList.ID.ToString("B"),
                    title = spList.Title,
                    defaultNewUrl = web.Url + "/" + spList.DefaultItemFormUrl,
                    rootFolder = web.Url + "/" + spList.RootFolder.ServerRelativeUrl
                }
            });
        }

        /// <summary>Bindable columns of the list, shaped for the designer property panel.</summary>
        // ---------------------------------------------------------------- POST

        private void SaveForm(HttpContext ctx, SPWeb web)
        {
            var design = ReadBody(ctx);
            var listId = ParseGuid((string)design["meta"]?["listId"]);
            var list = listId.TryGetList(web);
            RequireEditList(web, listId);

            var store = new SharePointFormFileStore(web);
            var stored = store.Save(design.ToString(Formatting.None), (string)design["meta"]?["id"]);

            WriteJson(ctx.Response, new
            {
                id = stored.Id, name = stored.Name,
                listTitle = list?.Title, saved = true
            });
        }

        private void PublishForm(HttpContext ctx, SPWeb web)
        {
            var body = ReadBody(ctx);
            var id = (string)body["id"] ?? ctx.Request["id"];
            if (string.IsNullOrEmpty(id)) throw new HttpException(400, "id required");

            var store = new SharePointFormFileStore(web);
            var stored = store.GetById(id);
            if (stored == null) throw new HttpException(404, "Form not found.");
            RequireEditList(web, stored.ListId);

            var manager = new PublishManager(web, store);
            var result = manager.Publish(id);
            WriteJson(ctx.Response, result);
        }

        private void UnpublishForm(HttpContext ctx, SPWeb web)
        {
            var listId = ParseGuid(ctx.Request["list"]);
            if (string.IsNullOrEmpty((string)ctx.Request["list"]))
            {
                var body = ReadBody(ctx);
                listId = ParseGuid((string)body["list"] ?? (string)body["listId"]);
            }
            RequireEditList(web, listId);
            var store = new SharePointFormFileStore(web);
            var manager = new PublishManager(web, store);
            manager.Unpublish(listId);
            WriteJson(ctx.Response, new { unpublished = true });
        }

        // ---------------------------------------------------------------- util

        private static JObject ReadBody(HttpContext ctx)
        {
            using (var r = new StreamReader(ctx.Request.InputStream, Encoding.UTF8))
            {
                var json = r.ReadToEnd();
                if (string.IsNullOrWhiteSpace(json)) throw new HttpException(400, "Empty body.");
                return JObject.Parse(json);
            }
        }

        private static Guid GetListId(HttpContext ctx, SPWeb web)
        {
            var raw = ctx.Request["list"] ?? SPContext.Current?.List?.ID.ToString();
            return ParseGuid(raw);
        }

        internal static Guid ParseGuid(string s)
        {
            Guid g;
            return Guid.TryParse(s?.Trim('{', '}'), out g) ? g : Guid.Empty;
        }

        private void RequireViewContext(SPWeb web)
        {
            if (!web.EffectiveBasePermissions.Has(SPBasePermissions.ViewListItems))
                throw new UnauthorizedAccessException("Insufficient permissions.");
        }

        /// <summary>Editing forms requires the classic "Manage Lists" right on the web.</summary>
        private void RequireEditList(SPWeb web, Guid listId)
        {
            if (!web.CurrentUser.PermissionsBase.Has(SPBasePermissions.ManageLists))
                throw new UnauthorizedAccessException(
                    "You need 'Manage Lists' permission on the site to design or publish forms.");
        }

        private void RequireReadList(SPWeb web, SPList list)
        {
            if (list == null || !list.EffectiveBasePermissions.Has(SPBasePermissions.ViewListItems))
                throw new UnauthorizedAccessException("You cannot read items of this list.");
        }

        private static void WriteJson(HttpResponse res, object payload)
        {
            res.Write(JsonConvert.SerializeObject(payload));
        }

        private static void WriteError(HttpResponse res, int status, string message, string[] errors)
        {
            res.StatusCode = status;
            WriteJson(res, new { error = message, errors });
        }
    }
}
