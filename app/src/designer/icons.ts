import type { SVGIcon } from "@progress/kendo-svg-icons";
import {
  textboxIcon, textareaIcon, awardNumberIcon, dollarIcon, dropdownIcon, checkboxCheckedIcon, calendarIcon,
  parameterDateTimeIcon, clockIcon, linkIcon, starIcon, tableIcon, paperclipIcon, userIcon, connectorIcon,
  fileHeaderIcon, freeTextIcon, codeIcon, imageIcon, minusIcon, hyperlinkOpenIcon, layoutSideBySideIcon,
  columnsIcon, addressBookTabsIcon, layoutStackedIcon, crosstabWizardIcon, formElementIcon
} from "@progress/kendo-svg-icons";

const MAP: Record<string, SVGIcon> = {
  text: textboxIcon, paragraph: textareaIcon, number: awardNumberIcon, currency: dollarIcon, list: dropdownIcon,
  toggle: checkboxCheckedIcon, calendar: calendarIcon, datetime: parameterDateTimeIcon, clock: clockIcon,
  link: linkIcon, star: starIcon, table: tableIcon, paperclip: paperclipIcon, user: userIcon, lookup: connectorIcon,
  heading: fileHeaderIcon, label: freeTextIcon, html: codeIcon, image: imageIcon, divider: minusIcon,
  button: hyperlinkOpenIcon, columns: layoutSideBySideIcon, columns3: columnsIcon, tabs: addressBookTabsIcon,
  accordion: layoutStackedIcon, wizard: crosstabWizardIcon
};

export const iconFor = (name: string): SVGIcon => MAP[name] || formElementIcon;

const TYPE_ICON: Record<string, string> = {
  singleText: "text", multiText: "paragraph", number: "number", currency: "currency", choice: "list", boolean: "toggle",
  date: "calendar", dateTime: "datetime", time: "clock", url: "link", rating: "star", lookup: "lookup", user: "user",
  attachments: "paperclip", table: "table", label: "label", heading: "heading", html: "html", image: "image",
  button: "button", divider: "divider", columns: "columns", tabs: "tabs", accordion: "accordion", wizard: "wizard"
};
export const iconForType = (t: string): SVGIcon => iconFor(TYPE_ICON[t] || "");
