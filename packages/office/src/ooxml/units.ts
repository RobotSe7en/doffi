export const EMU_PER_POINT = 12_700;
export const EMU_PER_INCH = 914_400;
export const EMU_PER_PIXEL = 9_525;
export const TWIPS_PER_POINT = 20;
export const HALF_POINTS_PER_POINT = 2;
export const ANGLE_UNITS_PER_DEGREE = 60_000;
export const PERCENT_UNITS = 100_000;

export const emuToPt = (value: number): number => value / EMU_PER_POINT;
export const ptToEmu = (value: number): number => Math.round(value * EMU_PER_POINT);
