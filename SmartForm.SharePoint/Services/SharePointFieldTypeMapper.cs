using Microsoft.SharePoint;
using SmartForm.Core;

namespace SmartForm.Services
{
    /// <summary>
    /// Maps a live SPField to the logical family used by the form schema.
    /// Shared by the schema endpoint and the publish pipeline.
    /// </summary>
    public static class SharePointFieldTypeMapper
    {
        public static SpFieldFamily Map(SPField f)
        {
            switch (f.TypeAsString)
            {
                case "Text": return SpFieldFamily.Text;
                case "Note": return SpFieldFamily.Note;
                case "Number": return SpFieldFamily.Number;
                case "Currency": return SpFieldFamily.Currency;
                case "DateTime": return SpFieldFamily.DateTime;
                case "Choice": return SpFieldFamily.Choice;
                case "MultiChoice": return SpFieldFamily.MultiChoice;
                case "Boolean": return SpFieldFamily.Boolean;
                case "Lookup":
                case "LookupMulti": return SpFieldFamily.Lookup;
                case "User":
                case "UserMulti": return SpFieldFamily.User;
                case "URL": return SpFieldFamily.Url;
                case "Calculated": return SpFieldFamily.Calculated;
                case "Attachments": return SpFieldFamily.Attachments;
                case "Computed":
                case "Counter": return SpFieldFamily.ReadOnly;
                default: return SpFieldFamily.None;
            }
        }
    }
}
