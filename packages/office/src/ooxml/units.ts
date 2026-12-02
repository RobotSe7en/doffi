export const EMU_PER_POINT = 12_700;

export const ptToEmu = (value: number): number => Math.round(value * EMU_PER_POINT);
