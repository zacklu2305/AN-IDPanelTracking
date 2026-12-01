import type { PieStatusPoint } from './dataUtils';

let pieMeasureCtx: CanvasRenderingContext2D | null | undefined;

const DEFAULT_SANS_FAMILY =
  '-apple-system, BlinkMacSystemFont, "SF Pro Text", "Inter", "Segoe UI", Roboto, sans-serif';
const DEFAULT_MONO_FAMILY =
  'ui-monospace, SFMono-Regular, "SF Mono", Menlo, Monaco, Consolas, monospace';

export function measureCalloutTextWidth(
  text: string,
  fontSize: number,
  fontWeight: number,
  mono = false,
  fontFamily?: string
): number {
  if (typeof document !== 'undefined') {
    if (pieMeasureCtx === undefined) {
      const canvas = document.createElement('canvas');
      pieMeasureCtx = canvas.getContext('2d');
    }
    if (pieMeasureCtx) {
      const family = fontFamily || (mono ? DEFAULT_MONO_FAMILY : DEFAULT_SANS_FAMILY);
      pieMeasureCtx.font = `${fontWeight} ${fontSize}px ${family}`;
      return pieMeasureCtx.measureText(text).width;
    }
  }
  return text.length * fontSize * (mono ? 0.62 : 0.56);
}

export interface PieCalloutBox {
  index: number;
  name: string;
  color: string;
  pct: number;
  edgeX: number;
  edgeY: number;
  anchorX: number;
  anchorY: number;
  lineDist: number;
  rectX: number;
  rectY: number;
  boxW: number;
  boxH: number;
}

export interface PieCalloutLayoutResult {
  cx: number;
  cy: number;
  radius: number;
  fontSize: number;
  compact: boolean;
  callouts: PieCalloutBox[];
}

export interface PieCalloutLayoutOptions {
  fontFamily?: string;
  baseFont?: number;
  nameFontWeight?: number;
  pctFontWeight?: number;
  padX?: number;
  dotAndGap?: number;
  boxH?: number;
  edgeMargin?: number;
  boxGap?: number;
  pieGap?: number;
  maxR?: number;
}

export function layoutPieCallouts(
  W: number,
  H: number,
  slices: PieStatusPoint[],
  isMobile = false,
  options?: PieCalloutLayoutOptions
): PieCalloutLayoutResult {
  const baseFont = options?.baseFont ?? (isMobile ? 12 : 13);
  const nameFontWeight = options?.nameFontWeight ?? 600;
  const pctFontWeight = options?.pctFontWeight ?? 500;
  const fontFamily = options?.fontFamily;

  const total = slices.reduce((sum, s) => sum + (s.value > 0 ? s.value : 0), 0);
  if (total <= 0 || W <= 0 || H <= 0) {
    return {
      cx: W / 2,
      cy: H / 2,
      radius: 0,
      fontSize: baseFont,
      compact: false,
      callouts: [],
    };
  }

  const RADIAN = Math.PI / 180;
  interface SliceInfo {
    index: number;
    name: string;
    color: string;
    pct: number;
    midAngle: number;
    cos: number;
    sin: number;
  }

  // Clockwise from 12 o'clock: startAngle = 90, endAngle = -270
  const positive: SliceInfo[] = [];
  let cursor = 90;
  slices.forEach((slice, index) => {
    const val = slice.value > 0 ? slice.value : 0;
    const sweep = (val / total) * 360;
    const midAngle = cursor - sweep / 2;
    cursor -= sweep;
    if (val <= 0) return;

    positive.push({
      index,
      name: slice.name,
      color: slice.color,
      pct: Math.round(slice.percent * 100),
      midAngle,
      cos: Math.cos(-midAngle * RADIAN),
      sin: Math.sin(-midAngle * RADIAN),
    });
  });

  const edgeMargin = options?.edgeMargin ?? 6;
  const minX = edgeMargin;
  const maxX = W - edgeMargin;
  const minY = edgeMargin;
  const maxY = H - edgeMargin;
  const boxGap = options?.boxGap ?? 8;
  const pieGap = options?.pieGap ?? 8;
  const minR = 70;

  interface FontPreset {
    fontSize: number;
    padExtra: number;
    padX?: number;
    dotAndGap?: number;
    boxH: number;
    compact: boolean;
  }

  const fontPresets: FontPreset[] =
    options?.boxH !== undefined
      ? [
          {
            fontSize: baseFont,
            padExtra: 34,
            padX: options.padX ?? 10,
            dotAndGap: options.dotAndGap ?? 14,
            boxH: options.boxH,
            compact: false,
          },
          {
            fontSize: Math.max(11, baseFont - 1),
            padExtra: 28,
            padX: Math.max(8, (options.padX ?? 10) - 2),
            dotAndGap: options.dotAndGap ?? 14,
            boxH: Math.max(44, options.boxH - 4),
            compact: true,
          },
          {
            fontSize: 11,
            padExtra: 24,
            padX: 7,
            dotAndGap: options.dotAndGap ?? 14,
            boxH: 40,
            compact: true,
          },
        ]
      : [
          { fontSize: baseFont, padExtra: 34, boxH: isMobile ? 42 : 44, compact: false },
          {
            fontSize: Math.max(11, baseFont - 1),
            padExtra: 28,
            boxH: 38,
            compact: true,
          },
          { fontSize: 11, padExtra: 24, boxH: 36, compact: true },
        ];

  type StackMode = 'normal' | 'stack-left-drop' | 'stack-mid-up';

  interface DraftBox extends SliceInfo {
    boxW: number;
    boxH: number;
    edgeX: number;
    edgeY: number;
    x: number;
    y: number;
  }

  const attemptLayout = (
    R: number,
    preset: FontPreset,
    mode: StackMode
  ): PieCalloutLayoutResult & { valid: boolean } => {
    const { fontSize, padExtra, boxH } = preset;
    const cx = W / 2;
    let cy = H / 2;
    if (mode !== 'normal') {
      cy = Math.min(maxY - R - pieGap - 4, H / 2 + 16);
    }

    const items: DraftBox[] = positive.map((p) => {
      const nameW = measureCalloutTextWidth(
        p.name,
        fontSize,
        nameFontWeight,
        false,
        fontFamily
      );
      const pctW = measureCalloutTextWidth(
        `${p.pct}%`,
        fontSize,
        pctFontWeight,
        false,
        fontFamily
      );
      const rawBoxW =
        preset.padX !== undefined && preset.dotAndGap !== undefined
          ? Math.ceil(Math.max(preset.dotAndGap + nameW, pctW) + preset.padX * 2)
          : Math.ceil(Math.max(nameW, pctW) + padExtra);
      const boxW = Math.min(rawBoxW, Math.max(60, W - edgeMargin * 2));
      const initDist = R + 26;
      return {
        ...p,
        boxW,
        boxH,
        edgeX: cx + R * p.cos,
        edgeY: cy + R * p.sin,
        x: cx + initDist * p.cos,
        y: cy + initDist * p.sin,
      };
    });

    // Stacking rule for crowded tops near 12 o'clock
    if (mode !== 'normal') {
      const topCrowded = items
        .filter((it) => it.sin < -0.35)
        .sort((a, b) => a.edgeX - b.edgeX);
      if (topCrowded.length >= 2) {
        if (mode === 'stack-left-drop') {
          topCrowded[0].x = minX + topCrowded[0].boxW / 2;
          topCrowded[0].y = minY + boxH / 2 + boxH + boxGap;
          for (let k = 1; k < topCrowded.length; k += 1) {
            topCrowded[k].y = minY + boxH / 2;
          }
        } else {
          topCrowded.forEach((it, idx) => {
            it.y =
              idx % 2 === 1
                ? minY + boxH / 2
                : minY + boxH / 2 + boxH + boxGap;
          });
        }
      }
    }

    const clampAndKeepOutsidePie = (it: DraftBox) => {
      const hw = it.boxW / 2;
      const hh = it.boxH / 2;
      const minCx = minX + hw;
      const maxCx = maxX - hw;
      const minCy = minY + hh;
      const maxCy = maxY - hh;

      it.x = Math.max(minCx, Math.min(maxCx, it.x));
      it.y = Math.max(minCy, Math.min(maxCy, it.y));

      const minClearR = R + pieGap;
      for (let k = 0; k < 8; k += 1) {
        const closestX = Math.max(it.x - hw, Math.min(cx, it.x + hw));
        const closestY = Math.max(it.y - hh, Math.min(cy, it.y + hh));
        const dx = closestX - cx;
        const dy = closestY - cy;
        const dist = Math.hypot(dx, dy);
        if (dist >= minClearR - 0.1) break;

        const push = minClearR - dist + 0.5;
        const nx = dist > 0.001 ? dx / dist : it.cos;
        const ny = dist > 0.001 ? dy / dist : it.sin;

        const nextX = Math.max(minCx, Math.min(maxCx, it.x + nx * push));
        const nextY = Math.max(minCy, Math.min(maxCy, it.y + ny * push));

        const movedX = Math.abs(nextX - it.x);
        const movedY = Math.abs(nextY - it.y);
        if (movedX < Math.abs(nx * push) * 0.5 && Math.abs(nx) > 0.15) {
          it.x = nextX;
          const edgeDx = Math.max(0, Math.max(cx - (it.x + hw), it.x - hw - cx));
          if (edgeDx < minClearR) {
            const reqDy = Math.sqrt(minClearR * minClearR - edgeDx * edgeDx);
            const yDir = it.y > cy ? 1 : it.y < cy ? -1 : it.sin >= 0 ? 1 : -1;
            it.y = Math.max(minCy, Math.min(maxCy, cy + yDir * (reqDy + hh + 0.5)));
          }
        } else if (movedY < Math.abs(ny * push) * 0.5 && Math.abs(ny) > 0.15) {
          it.y = nextY;
          const edgeDy = Math.max(0, Math.max(cy - (it.y + hh), it.y - hh - cy));
          if (edgeDy < minClearR) {
            const reqDx = Math.sqrt(minClearR * minClearR - edgeDy * edgeDy);
            const xDir = it.x > cx ? 1 : it.x < cx ? -1 : it.cos >= 0 ? 1 : -1;
            it.x = Math.max(minCx, Math.min(maxCx, cx + xDir * (reqDx + hw + 0.5)));
          }
        } else {
          it.x = nextX;
          it.y = nextY;
        }
      }
    };

    for (const it of items) {
      clampAndKeepOutsidePie(it);
    }

    // Up to 80 rounds resolving overlaps
    for (let iter = 0; iter < 80; iter += 1) {
      let anyOverlap = false;
      for (let i = 0; i < items.length; i += 1) {
        for (let j = i + 1; j < items.length; j += 1) {
          const a = items[i];
          const b = items[j];
          const overlapX = (a.boxW + b.boxW) / 2 + boxGap - Math.abs(a.x - b.x);
          const overlapY = (a.boxH + b.boxH) / 2 + boxGap - Math.abs(a.y - b.y);
          if (overlapX > 0 && overlapY > 0) {
            anyOverlap = true;
            let pushHorizontal: boolean;
            if (iter < 40) {
              const sameRow = Math.abs(a.y - b.y) < boxH * 0.5;
              const avgAbsCos = (Math.abs(a.cos) + Math.abs(b.cos)) / 2;
              const avgAbsSin = (Math.abs(a.sin) + Math.abs(b.sin)) / 2;
              if (sameRow && avgAbsSin > 0.45) {
                pushHorizontal = true;
              } else if (avgAbsSin > 0.65 && avgAbsSin > avgAbsCos) {
                pushHorizontal = true;
              } else if (avgAbsCos > 0.65 && avgAbsCos > avgAbsSin) {
                pushHorizontal = false;
              } else {
                pushHorizontal = overlapX <= overlapY;
              }
            } else {
              pushHorizontal = overlapX <= overlapY;
            }

            if (pushHorizontal) {
              const leftBox = a.edgeX <= b.edgeX ? a : b;
              const rightBox = leftBox === a ? b : a;
              const half = overlapX / 2 + 0.25;
              const prevL = leftBox.x;
              const prevR = rightBox.x;
              leftBox.x -= half;
              rightBox.x += half;
              clampAndKeepOutsidePie(leftBox);
              clampAndKeepOutsidePie(rightBox);
              const movedL = prevL - leftBox.x;
              const movedR = rightBox.x - prevR;
              const deficit = overlapX + 0.5 - (movedL + movedR);
              if (deficit > 0.5) {
                if (movedR < half - 0.5) {
                  leftBox.x -= deficit;
                  clampAndKeepOutsidePie(leftBox);
                } else if (movedL < half - 0.5) {
                  rightBox.x += deficit;
                  clampAndKeepOutsidePie(rightBox);
                }
              }
            } else {
              const topBox = a.edgeY <= b.edgeY ? a : b;
              const botBox = topBox === a ? b : a;
              const half = overlapY / 2 + 0.25;
              const prevT = topBox.y;
              const prevB = botBox.y;
              topBox.y -= half;
              botBox.y += half;
              clampAndKeepOutsidePie(topBox);
              clampAndKeepOutsidePie(botBox);
              const movedT = prevT - topBox.y;
              const movedB = botBox.y - prevB;
              const deficit = overlapY + 0.5 - (movedT + movedB);
              if (deficit > 0.5) {
                if (movedB < half - 0.5) {
                  topBox.y -= deficit;
                  clampAndKeepOutsidePie(topBox);
                } else if (movedT < half - 0.5) {
                  botBox.y += deficit;
                  clampAndKeepOutsidePie(botBox);
                }
              }
            }
          }
        }
      }
      if (!anyOverlap) break;
    }

    // Verify all boxes inside bounds, outside pie (+pieGap), and zero overlap
    let valid = true;
    for (const it of items) {
      const left = it.x - it.boxW / 2;
      const right = it.x + it.boxW / 2;
      const top = it.y - it.boxH / 2;
      const bottom = it.y + it.boxH / 2;
      if (
        left < minX - 0.5 ||
        right > maxX + 0.5 ||
        top < minY - 0.5 ||
        bottom > maxY + 0.5
      ) {
        valid = false;
        break;
      }
      const closestX = Math.max(left, Math.min(cx, right));
      const closestY = Math.max(top, Math.min(cy, bottom));
      if (Math.hypot(closestX - cx, closestY - cy) - R < pieGap - 0.5) {
        valid = false;
        break;
      }
    }
    if (valid) {
      for (let i = 0; i < items.length && valid; i += 1) {
        for (let j = i + 1; j < items.length; j += 1) {
          const a = items[i];
          const b = items[j];
          const ox = (a.boxW + b.boxW) / 2 + boxGap - 0.5 - Math.abs(a.x - b.x);
          const oy = (a.boxH + b.boxH) / 2 + boxGap - 0.5 - Math.abs(a.y - b.y);
          if (ox > 0 && oy > 0) {
            valid = false;
            break;
          }
        }
      }
    }

    // Center combined bounding box of pie + callouts vertically in the chart area
    let bbTop = cy - R;
    let bbBottom = cy + R;
    for (const it of items) {
      bbTop = Math.min(bbTop, it.y - it.boxH / 2);
      bbBottom = Math.max(bbBottom, it.y + it.boxH / 2);
    }
    let shiftY = H / 2 - (bbTop + bbBottom) / 2;
    if (bbTop + shiftY < minY) shiftY = minY - bbTop;
    if (bbBottom + shiftY > maxY) shiftY = maxY - bbBottom;
    cy += shiftY;

    const callouts: PieCalloutBox[] = items.map((it) => {
      const y = it.y + shiftY;
      const edgeX = cx + R * it.cos;
      const edgeY = cy + R * it.sin;
      const rectX = it.x - it.boxW / 2;
      const rectY = y - it.boxH / 2;
      const anchorX = Math.max(rectX, Math.min(edgeX, rectX + it.boxW));
      const anchorY = Math.max(rectY, Math.min(edgeY, rectY + it.boxH));
      const lineDist = Math.hypot(anchorX - edgeX, anchorY - edgeY);

      return {
        index: it.index,
        name: it.name,
        color: it.color,
        pct: it.pct,
        edgeX,
        edgeY,
        anchorX,
        anchorY,
        lineDist,
        rectX,
        rectY,
        boxW: it.boxW,
        boxH: it.boxH,
      };
    });

    return {
      valid,
      cx,
      cy,
      radius: R,
      fontSize: preset.fontSize,
      compact: preset.compact,
      callouts,
    };
  };

  const naturalMaxR = Math.floor(Math.min(W, H) / 2) - Math.max(8, edgeMargin);
  const startR = Math.max(
    minR,
    options?.maxR !== undefined ? Math.min(naturalMaxR, options.maxR) : naturalMaxR
  );
  const modes: StackMode[] = ['normal', 'stack-left-drop', 'stack-mid-up'];
  let bestFallback: PieCalloutLayoutResult | null = null;

  for (let R = startR; R >= minR; R -= 6) {
    for (const mode of modes) {
      const res = attemptLayout(R, fontPresets[0], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }
  if ((startR - minR) % 6 !== 0) {
    for (const mode of modes) {
      const res = attemptLayout(minR, fontPresets[0], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }

  // Last resort at R = 70px: reduce font (min 11px) and shrink box padding
  for (let p = 1; p < fontPresets.length; p += 1) {
    for (const mode of modes) {
      const res = attemptLayout(minR, fontPresets[p], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }

  // Absolute no-overlap guarantee on ultra-narrow viewports
  for (let R = minR - 6; R >= 40; R -= 6) {
    for (const mode of modes) {
      const res = attemptLayout(R, fontPresets[fontPresets.length - 1], mode);
      if (res.valid) return res;
      bestFallback = res;
    }
  }

  return (
    bestFallback ?? {
      cx: W / 2,
      cy: H / 2,
      radius: minR,
      fontSize: baseFont,
      compact: false,
      callouts: [],
    }
  );
}
