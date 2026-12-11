using System;
using System.Collections.Generic;

namespace SmartForm.Core.Compiler
{
    /// <summary>
    /// Knowledge about which component types and "show as" options are legal,
    /// shared between the designer schema.ashx and the compiler.
    /// </summary>
    public static class ComponentDefaults
    {
        /// <summary>Allowed "show as" values per component type. Empty = default rendering only.</summary>
        public static readonly Dictionary<string, string[]> ShowAsByType =
            new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            { ComponentTypes.Choice,      new[] { ShowAs.Dropdown, ShowAs.Radio, ShowAs.Checkbox } },
            { ComponentTypes.Boolean,     new[] { ShowAs.Checkbox, ShowAs.Radio, ShowAs.Toggle } },
            { ComponentTypes.MultiLineText, new[] { ShowAs.Plain, ShowAs.Html } },
            { ComponentTypes.User,        new[] { ShowAs.Picker, ShowAs.Dropdown } },
            { ComponentTypes.Lookup,      new[] { ShowAs.Dropdown, ShowAs.List } },
            { ComponentTypes.Number,      new[] { "input", "slider" } },
            { ComponentTypes.Url,         new[] { "input", "buttons" } }
        };

        /// <summary>Default showAs when none is given.</summary>
        public static readonly Dictionary<string, string> DefaultShowAs =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { ComponentTypes.Choice, ShowAs.Dropdown },
            { ComponentTypes.Boolean, ShowAs.Checkbox },
            { ComponentTypes.MultiLineText, ShowAs.Plain },
            { ComponentTypes.User, ShowAs.Picker },
            { ComponentTypes.Lookup, ShowAs.Dropdown },
            { ComponentTypes.Number, "input" },
            { ComponentTypes.Url, "input" }
        };

        /// <summary>
        /// Maps a SharePoint field family to the component type the designer suggests
        /// when auto-binding a column (used by /api/schema.ashx and "Add from columns").
        /// </summary>
        public static string SuggestedComponent(SpFieldFamily family)
        {
            switch (family)
            {
                case SpFieldFamily.Text:        return ComponentTypes.SingleLineText;
                case SpFieldFamily.Note:        return ComponentTypes.MultiLineText;
                case SpFieldFamily.Number:      return ComponentTypes.Number;
                case SpFieldFamily.Currency:    return ComponentTypes.Currency;
                case SpFieldFamily.Boolean:     return ComponentTypes.Boolean;
                case SpFieldFamily.Choice:      return ComponentTypes.Choice;
                case SpFieldFamily.MultiChoice: return ComponentTypes.Choice;
                case SpFieldFamily.Lookup:      return ComponentTypes.Lookup;
                case SpFieldFamily.User:        return ComponentTypes.User;
                case SpFieldFamily.Url:         return ComponentTypes.Url;
                case SpFieldFamily.Attachments: return ComponentTypes.Attachments;
                case SpFieldFamily.DateTime:    return ComponentTypes.DateTime;
                default:                        return ComponentTypes.SingleLineText;
            }
        }

        /// <summary>Default showAs for an auto-bound SP column of the given family.</summary>
        public static string SuggestedShowAs(SpFieldFamily family, bool multiple)
        {
            switch (family)
            {
                case SpFieldFamily.Note:        return ShowAs.Plain;
                case SpFieldFamily.Choice:
                case SpFieldFamily.Lookup:      return ShowAs.Dropdown;
                case SpFieldFamily.MultiChoice: return ShowAs.Checkbox;
                case SpFieldFamily.User:        return ShowAs.Picker;
                case SpFieldFamily.Boolean:     return ShowAs.Checkbox;
                default:                        return null;
            }
        }

        public static bool IsAllowedShowAs(string componentType, string showAs)
        {
            string[] allowed;
            if (!ShowAsByType.TryGetValue(componentType ?? "", out allowed))
                return string.IsNullOrEmpty(showAs);
            return string.IsNullOrEmpty(showAs) || Array.IndexOf(allowed, showAs) >= 0;
        }
    }
}
