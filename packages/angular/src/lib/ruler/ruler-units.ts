// Presentation-only unit arithmetic for the rulers. A twip is 1/20 point, so 1 inch is 1440
// twips. CSS defines 1 inch as 96 px.

/** Twips in one inch. @internal */
export const TWIPS_PER_INCH = 1440;
/** Twips in one centimeter, rounded as Word rounds it. @internal */
export const TWIPS_PER_CM = 567;
/** The smallest distance, in twips, that the rulers keep between two opposite margins. @internal */
export const MIN_CONTENT_TWIPS = 720;

/** Twips to CSS pixels at zoom 1. @internal */
export function twipsToPixels(twips: number): number {
  return (twips / TWIPS_PER_INCH) * 96;
}

/** CSS pixels at zoom 1 to twips. @internal */
export function pixelsToTwips(px: number): number {
  return (px / 96) * TWIPS_PER_INCH;
}

/** A CSS length rounded to two decimals, for example `"12.5px"`. @internal */
export function formatPx(px: number): string {
  return `${Math.round(px * 100) / 100}px`;
}
