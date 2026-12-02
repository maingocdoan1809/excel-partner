/** `#RRGGBB` as the number WPS takes for colours (blue, green, red order), the same in every WPS application. */
export function toColor(hex: string): number {
  const value = parseInt(hex.replace(/^#/, ""), 16);
  return ((value & 0xff) << 16) | (value & 0xff00) | (value >> 16);
}

/** The `#RRGGBB` of a colour number WPS reports (blue, green, red order). */
export function fromColor(color: number): string {
  const value = ((color & 0xff) << 16) | (color & 0xff00) | ((color >> 16) & 0xff);
  return `#${value.toString(16).padStart(6, "0").toUpperCase()}`;
}
