import type * as React from "react";

/** Legacy theme names (themes/*.css of the farm solution) mapped to accent colors. */
export const THEMES: Record<string, string> = {
  blue: "#0f6cbd",
  darkBlue: "#1f3a68",
  green: "#107c41",
  orange: "#ca5010",
  red: "#c50f1f",
  purple: "#5c2e91",
  gray: "#4a4a4a"
};

/** CSS variables consumed by smartform.css and by the Kendo Default theme. */
export function accentStyle(theme?: string): React.CSSProperties {
  const c = theme && theme.startsWith("#") ? theme : THEMES[theme || "blue"] || THEMES.blue;
  return {
    ["--sf-accent" as any]: c,
    ["--kendo-color-primary" as any]: c,
    ["--kendo-color-primary-hover" as any]: `color-mix(in srgb, ${c} 88%, black)`,
    ["--kendo-color-primary-active" as any]: `color-mix(in srgb, ${c} 78%, black)`,
    ["--kendo-color-primary-subtle" as any]: `color-mix(in srgb, ${c} 12%, white)`,
    ["--kendo-color-primary-emphasis" as any]: `color-mix(in srgb, ${c} 60%, white)`,
    ["--kendo-color-primary-on-surface" as any]: c
  };
}
