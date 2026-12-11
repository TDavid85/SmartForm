using System;

namespace SmartForm.Core
{
    /// <summary>
    /// Stable string identifiers for every component a form can contain.
    /// The same values are used by the designer (JS) and the runtime renderer,
    /// and become the "type" attribute inside the form JSON schema.
    /// </summary>
    public static class ComponentTypes
    {
        // ---- Fields (bound to data / SharePoint columns) ----
        public const string SingleLineText  = "singleText";
        public const string MultiLineText   = "multiText";
        public const string Number          = "number";
        public const string Currency        = "currency";
        public const string Choice          = "choice";       // dropdown / radio / checkbox via showAs
        public const string Boolean         = "boolean";      // toggle / checkbox / yes-no radio
        public const string Date            = "date";
        public const string DateTime        = "dateTime";
        public const string Time            = "time";
        public const string Url             = "url";
        public const string Rating          = "rating";
        public const string Lookup          = "lookup";       // SP lookup list
        public const string User            = "user";         // SP person or group
        public const string Attachments     = "attachments";
        public const string Table           = "table";        // editable data table stored as JSON

        // ---- Presentation controls (never bound to a column) ----
        public const string Label   = "label";
        public const string Html    = "html";
        public const string Image   = "image";
        public const string Button  = "button";
        public const string Heading = "heading";

        // ---- Containers ----
        public const string Columns  = "columns";
        public const string Tabs     = "tabs";
        public const string Accordion = "accordion";
        public const string Wizard   = "wizard";

        public static readonly string[] FieldTypes =
        {
            SingleLineText, MultiLineText, Number, Currency, Choice, Boolean,
            Date, DateTime, Time, Url, Rating, Lookup, User, Attachments, Table
        };

        public static bool IsField(string type)
        {
            return Array.IndexOf(FieldTypes, type) >= 0;
        }
    }

    /// <summary>
    /// "Show as" render hints. A single component type can render in several ways,
    /// exactly like a SharePoint column (e.g. Choice -> dropdown / radio / checkboxes).
    /// </summary>
    public static class ShowAs
    {
        public const string Dropdown = "dropdown";
        public const string Radio    = "radio";
        public const string Checkbox = "checkbox";
        public const string Toggle   = "toggle";
        public const string Plain    = "plain";
        public const string Html     = "html";
        public const string Picker   = "picker";
        public const string List     = "list";
    }

    /// <summary>Logical SharePoint column families used when validating a binding.</summary>
    public enum SpFieldFamily
    {
        None,
        Text,
        Note,
        Number,
        Currency,
        DateTime,
        Boolean,
        Choice,
        MultiChoice,
        Lookup,
        User,
        Url,
        Calculated,
        Attachments,
        ReadOnly
    }
}
