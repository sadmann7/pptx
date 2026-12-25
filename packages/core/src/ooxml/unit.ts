// 914400 EMU per inch at 96 px per inch.
export function emuToPx(emu: number): number {
  return (emu / 914400) * 96;
}

// OOXML requires integer EMU.
export function pxToEmu(px: number): number {
  return Math.round((px / 96) * 914400);
}

// OOXML angles are integer 60000ths of a degree.
export function degToAngle(deg: number): number {
  return Math.round(deg * 60000);
}

export function angleToDeg(angle: number): number {
  return angle / 60000;
}

export function pctToDecimal(pct: number): number {
  return pct / 100000;
}

export function ptToPx(pt: number): number {
  return (pt * 96) / 72;
}
