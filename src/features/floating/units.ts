/*
 * The unit boundary for floating objects.
 *
 * Document units are EMU (English Metric Units) — the unit DrawingML stores
 * natively, and the only one of the four that divides exactly into all the
 * others: 9525 per CSS px, 12700 per point, 635 per twip, 914400 per inch.
 * Storing px would make the model a record of whatever the browser happened to
 * lay out at the author's zoom; storing EMU makes it a measurement.
 *
 * Every conversion out of the model goes through this file:
 *
 *     document units (EMU) -> editor px -> PDF pt -> DOCX EMU/twips
 */

/** A length in English Metric Units. Structural only: EMU are plain numbers. */
export type Emu = number;

export const EMU_PER_PX = 9525;
export const EMU_PER_PT = 12700;
export const EMU_PER_TWIP = 635;
export const EMU_PER_INCH = 914400;

/*
 * Rounded, never truncated: a box dragged to 220px and read back as 219 would
 * creep a pixel smaller on every round trip through the model.
 */
const round = (value: number): number => Math.round(value);

export const pxToEmu = (px: number): Emu => round(px * EMU_PER_PX);
export const emuToPx = (emu: Emu): number => emu / EMU_PER_PX;

export const ptToEmu = (pt: number): Emu => round(pt * EMU_PER_PT);
export const emuToPt = (emu: Emu): number => emu / EMU_PER_PT;

export const twipsToEmu = (twips: number): Emu => round(twips * EMU_PER_TWIP);
export const emuToTwips = (emu: Emu): number => round(emu / EMU_PER_TWIP);

export const inchesToEmu = (inches: number): Emu => round(inches * EMU_PER_INCH);

/**
 * Rotation as DrawingML counts it: sixtieths of a degree, normalised to a
 * single positive turn so a box spun round twice is stored as where it points.
 */
export const degreesToRotation = (degrees: number): number =>
    round((((degrees % 360) + 360) % 360) * 60000);

export const rotationToDegrees = (rotation: number): number => rotation / 60000;
