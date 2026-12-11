using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Newtonsoft.Json.Linq;

namespace SmartForm.Core.Compiler
{
    /// <summary>
    /// Turns a designer document ("smartform/1") into the runtime payload
    /// ("smartform-runtime/1") consumed by the SmartForm runtime (app/src/runtime):
    ///  - guarantees unique field keys per view and generates the field index
    ///    used by the renderer / REST value mapping;
    ///  - strips designer-only metadata;
    ///  - normalizes options, showAs and validation;
    ///  - optionally verifies bindings against the live list schema.
    /// </summary>
    public class JsonFormCompiler
    {
        private static readonly Regex KeyRx = new Regex("^[A-Za-z_][A-Za-z0-9_]{0,31}$");
        private static readonly string[] ValidViews = { "new", "edit", "display" };

        /// <summary>
        /// <param name="design">the full design document JSON</param>
        /// <param name="listFields">internal field name -> SP family ("Choice", "Note"...). Null skips binding checks.</param>
        /// </summary>
        public JObject Compile(JObject design, IDictionary<string, string> listFields)
        {
            var errors = new List<string>();
            var views = design["views"] as JObject ?? new JObject();

            var runtime = new JObject
            {
                ["schema"] = "smartform-runtime/1",
                ["meta"] = Clone(design["meta"] as JObject),
                ["settings"] = CompileSettings(design["settings"] as JObject),
                ["views"] = new JObject()
            };

            foreach (var viewProp in views.Properties())
            {
                if (!ValidViews.Contains(viewProp.Name, StringComparer.OrdinalIgnoreCase))
                {
                    errors.Add("Unknown view '" + viewProp.Name + "'.");
                    continue;
                }

                var view = CompileView(viewProp.Name.ToLowerInvariant(),
                    viewProp.Value as JObject, listFields, errors);
                ((JObject)runtime["views"])[viewProp.Name.ToLowerInvariant()] = view;
            }

            foreach (var v in ValidViews)
            {
                if (runtime["views"][v] == null)
                {
                    ((JObject)runtime["views"])[v] = new JObject
                    {
                        ["root"] = new JArray(),
                        ["fields"] = new JObject()
                    };
                }
            }

            if (errors.Count > 0)
                throw new FormCompilationException(errors.Distinct().ToArray());

            return runtime;
        }

        private static JObject CompileSettings(JObject settings)
        {
            var s = Clone(settings) ?? new JObject();
            if (s["theme"] == null) s["theme"] = "blue";
            if (s["labelPosition"] == null) s["labelPosition"] = "top";
            if (s["toolbar"] == null) s["toolbar"] = true;
            if (s["afterSubmit"] == null) s["afterSubmit"] = "close";
            return s;
        }

        private JObject CompileView(string viewName, JObject view,
            IDictionary<string, string> listFields, List<string> errors)
        {
            var usedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var usedBinds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var fieldIndex = new JObject();
            var root = new JArray();

            var source = (view?["root"] as JArray) ?? new JArray();
            int auto = 1;
            foreach (var node in source.OfType<JObject>())
            {
                var compiled = CompileNode(node, viewName, listFields, usedKeys, usedBinds,
                    fieldIndex, errors, () => "Field" + auto++);
                if (compiled != null) root.Add(compiled);
            }

            return new JObject { ["root"] = root, ["fields"] = fieldIndex };
        }

        private JObject CompileNode(JObject node, string viewName,
            IDictionary<string, string> listFields,
            HashSet<string> usedKeys, HashSet<string> usedBinds,
            JObject fieldIndex, List<string> errors, Func<string> nextKey)
        {
            var kind = (string)node["kind"] ?? InferKind(node);
            var type = (string)node["type"];
            if (string.IsNullOrEmpty(type))
            {
                errors.Add("A " + kind + " component in the '" + viewName +
                           "' view has no type and was skipped.");
                return null;
            }

            var key = (string)node["key"];
            if (string.IsNullOrEmpty(key) || !KeyRx.IsMatch(key))
                key = nextKey();
            while (usedKeys.Contains(key)) key = nextKey();
            usedKeys.Add(key);

            var outNode = new JObject
            {
                ["kind"] = kind,
                ["type"] = type,
                ["key"] = key,
                ["title"] = (string)node["title"] ?? (string)node["text"] ?? type
            };

            var props = CompileProps(node, type, key, viewName, errors);

            if (kind == "field")
            {
                var bind = CompileBinding(node, type, props, listFields, usedBinds, viewName, errors);
                if (bind != null) outNode["bind"] = bind;
                outNode["props"] = props;
                // data table column schema travels with the field node
                if (type == ComponentTypes.Table)
                    outNode["columns"] = node["columns"] ?? new JArray();
                fieldIndex[key] = BuildFieldIndexEntry(type, props, bind);
            }
            else if (kind == "control")
            {
                outNode["props"] = props;
                if (type == ComponentTypes.Button)
                {
                    outNode["action"] = node["action"] ?? null;
                }
            }
            else // container
            {
                outNode["props"] = props;
                CompileChildren(node, outNode, type, viewName, listFields,
                    usedKeys, usedBinds, fieldIndex, errors, nextKey);
            }

            return outNode;
        }

        private void CompileChildren(JObject node, JObject outNode, string type, string viewName,
            IDictionary<string, string> listFields,
            HashSet<string> usedKeys, HashSet<string> usedBinds,
            JObject fieldIndex, List<string> errors, Func<string> nextKey)
        {
            if (type == ComponentTypes.Columns)
            {
                var cols = new JArray();
                foreach (var col in ((node["columns"] as JArray) ?? new JArray()).OfType<JObject>())
                {
                    var kids = CompileList(col["children"] as JArray, viewName, listFields,
                        usedKeys, usedBinds, fieldIndex, errors, nextKey);
                    cols.Add(new JObject
                    {
                        ["span"] = col["span"] ?? 12 / Math.Max(1, ((node["columns"] as JArray) ?? new JArray()).Count),
                        ["children"] = kids
                    });
                }
                if (cols.Count == 0)
                    cols.Add(new JObject { ["span"] = 12, ["children"] = new JArray() });
                outNode["columns"] = cols;
            }
            else if (type == ComponentTypes.Tabs || type == ComponentTypes.Accordion || type == ComponentTypes.Wizard)
            {
                var items = new JArray();
                foreach (var item in ((node["items"] as JArray) ?? new JArray()).OfType<JObject>())
                {
                    var kids = CompileList(item["children"] as JArray, viewName, listFields,
                        usedKeys, usedBinds, fieldIndex, errors, nextKey);
                    items.Add(new JObject
                    {
                        ["title"] = item["title"] ?? "Item",
                        ["children"] = kids
                    });
                }
                if (items.Count == 0)
                    items.Add(new JObject { ["title"] = "Tab 1", ["children"] = new JArray() });
                outNode["items"] = items;
            }
        }

        private JArray CompileList(JArray list, string viewName,
            IDictionary<string, string> listFields,
            HashSet<string> usedKeys, HashSet<string> usedBinds,
            JObject fieldIndex, List<string> errors, Func<string> nextKey)
        {
            var result = new JArray();
            foreach (var child in (list ?? new JArray()).OfType<JObject>())
            {
                var c = CompileNode(child, viewName, listFields, usedKeys, usedBinds,
                    fieldIndex, errors, nextKey);
                if (c != null) result.Add(c);
            }
            return result;
        }

        private static JObject CompileProps(JObject node, string type, string key, string viewName, List<string> errors)
        {
            var props = Clone(node["props"] as JObject) ?? new JObject();
            props.Remove("_ui"); // designer-only metadata never reaches the runtime

            // booleans
            foreach (var flag in new[] { "required", "readonly", "hidden", "multiple" })
            {
                if (props[flag] != null)
                    props[flag] = Truthy(props[flag]);
            }

            // options normalization
            if (props["options"] is JArray opts)
            {
                var norm = new JArray();
                foreach (var o in opts.OfType<JObject>())
                {
                    var value = (string)(o["value"] ?? o["text"] ?? o["Key"] ?? "");
                    var text = (string)(o["text"] ?? o["value"] ?? value);
                    if (string.IsNullOrEmpty(value) && string.IsNullOrEmpty(text)) continue;
                    norm.Add(new JObject { ["value"] = value, ["text"] = text });
                }
                props["options"] = norm;

                bool needsOptions = type == ComponentTypes.Choice;
                if (needsOptions && norm.Count == 0)
                    errors.Add("Choice field '" + key + "' in the '" + viewName +
                               "' view has no options (add at least one in the properties panel).");

                // "default multiple" hint straight from choice options container
            }

            // showAs whitelist
            var showAs = (string)props["showAs"];
            if (!ComponentDefaults.IsAllowedShowAs(type, showAs))
                showAs = null;
            if (showAs == null)
                showAs = FirstOptionShowAs(props, type);
            if (showAs != null) props["showAs"] = showAs;

            return props;
        }

        private static string FirstOptionShowAs(JObject props, string type)
        {
            string def;
            return ComponentDefaults.DefaultShowAs.TryGetValue(type, out def) &&
                   (props["options"] == null || type != ComponentTypes.Choice)
                ? def
                : (ComponentDefaults.DefaultShowAs.TryGetValue(type, out def) ? def : null);
        }

        private static JObject CompileBinding(JObject node, string type, JObject props,
            IDictionary<string, string> listFields, HashSet<string> usedBinds,
            string viewName, List<string> errors)
        {
            var bind = Clone(node["bind"] as JObject);
            var field = bind?["field"] != null ? (string)bind["field"] : null;

            // Legacy/simple form: props.spField
            if (string.IsNullOrEmpty(field))
                field = (string)props["spField"];
            props.Remove("spField");

            if (string.IsNullOrEmpty(field)) return null; // free field, renderer keeps value in memory

            if (!KeyRx.IsMatch(field))
            {
                errors.Add("Column binding '" + field + "' (" + (string)node["title"] +
                           ") is not a valid SharePoint internal name ('" + viewName + "' view).");
                return null;
            }

            if (listFields != null)
            {
                string family;
                if (!listFields.TryGetValue(field, out family))
                {
                    errors.Add("Field '" + field + "' (title '" + (string)node["title"] +
                               "') does not exist on the list in the '" + viewName + "' view.");
                    return null;
                }
                if (family == "ReadOnly" || family == "Calculated")
                {
                    errors.Add("Column '" + field + "' is read-only; show it with a label or bind another column ('" + viewName + "' view).");
                }
                if (usedBinds.Contains(field))
                {
                    errors.Add("Column '" + field + "' is bound twice in the '" + viewName + "' view.");
                    return null;
                }

                // keep the schema honest about multiplicity / showAs
                if (family == "MultiChoice") props["multiple"] = true;
                if (family == "Choice") props["multiple"] = false;
                props["spFamily"] = family;
            }

            usedBinds.Add(field);
            var result = bind ?? new JObject();
            result["field"] = field;
            return result;
        }

        private static JObject BuildFieldIndexEntry(string type, JObject props, JObject bind)
        {
            return new JObject
            {
                ["type"] = type,
                ["showAs"] = props["showAs"],
                ["multiple"] = props["multiple"] ?? false,
                ["required"] = props["required"] ?? false,
                ["readonly"] = props["readonly"] ?? false,
                ["hidden"] = props["hidden"] ?? false,
                ["bind"] = bind?["field"],
                ["family"] = props["spFamily"] ?? (bind?["type"] != null ? (string)bind["type"] : null),
                ["lookupList"] = bind?["list"],
                ["lookupField"] = bind?["displayField"]
            };
        }

        // ---------------- helpers ----------------

        private static string InferKind(JObject node)
        {
            var type = (string)node["type"] ?? "";
            if (Array.IndexOf(ComponentTypes.FieldTypes, type) >= 0) return "field";
            switch (type)
            {
                case ComponentTypes.Columns:
                case ComponentTypes.Tabs:
                case ComponentTypes.Accordion:
                case ComponentTypes.Wizard:
                    return "container";
                default:
                    return "control";
            }
        }

        private static JValue Truthy(JToken v)
        {
            if (v == null) return null;
            if (v.Type == JTokenType.Boolean) return (JValue)v;
            if (v.Type == JTokenType.Integer) return new JValue(((int)v) != 0);
            if (v.Type == JTokenType.String)
            {
                bool b;
                return new JValue(bool.TryParse((string)v, out b) && b);
            }
            return new JValue(false);
        }

        private static JObject Clone(JObject src)
        {
            return src == null ? null : (JObject)src.DeepClone();
        }
    }
}
