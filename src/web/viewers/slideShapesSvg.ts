export interface SlideShapeSvgInput {
  kind: 'text' | 'image' | 'table' | 'shape' | 'connector';
  flipH?: boolean;
  flipV?: boolean;
  fillCss?: string;
  fillHex?: string;
  fillGradient?: {
    angleDeg: number;
    stops: Array<{ posPct: number; color: string }>;
  };
  strokeColor?: string;
  strokeWidthPt?: number;
  strokeDash?: 'solid' | 'dash' | 'dot' | 'dashDot';
  headEnd?: 'none' | 'triangle' | 'stealth' | 'arrow' | 'oval' | 'diamond';
  tailEnd?: 'none' | 'triangle' | 'stealth' | 'arrow' | 'oval' | 'diamond';
  prstGeom?: string;
  adjustValues?: Record<string, number>;
  svgPath?: string;
  svgViewBox?: string;
}

function escapeAttr(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildMarkerDef(
  id: string,
  kind: NonNullable<SlideShapeSvgInput['headEnd']>,
  color: string,
  strokePx: number,
): string {
  const size = Math.max(8, Math.min(22, Number((strokePx * 4.2).toFixed(1))));
  const safeColor = escapeAttr(color);
  let body = '';
  let refX = '8.5';

  if (kind === 'triangle') {
    body = `<path d="M 0 1.2 L 9.5 5 L 0 8.8 Z" fill="${safeColor}" />`;
  } else if (kind === 'stealth') {
    body = `<path d="M 0 1.2 L 9.5 5 L 0 8.8 L 2.8 5 Z" fill="${safeColor}" />`;
  } else if (kind === 'arrow') {
    body = `<path d="M 1.5 1.5 L 9 5 L 1.5 8.5" fill="none" stroke="${safeColor}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" />`;
  } else if (kind === 'oval') {
    refX = '5';
    body = `<circle cx="5" cy="5" r="3.6" fill="${safeColor}" />`;
  } else if (kind === 'diamond') {
    refX = '5';
    body = `<path d="M 5 1 L 9 5 L 5 9 L 1 5 Z" fill="${safeColor}" />`;
  } else {
    return '';
  }

  return `<marker id="${escapeAttr(id)}" viewBox="0 0 10 10" refX="${refX}" refY="5" markerWidth="${size}" markerHeight="${size}" orient="auto-start-reverse" markerUnits="userSpaceOnUse">${body}</marker>`;
}

function buildGradientDef(
  id: string,
  grad: NonNullable<SlideShapeSvgInput['fillGradient']>,
): string {
  const rad = (((grad.angleDeg - 90) % 360) * Math.PI) / 180;
  const dx = Math.cos(rad);
  const dy = Math.sin(rad);
  const x1 = (50 - dx * 50).toFixed(1);
  const y1 = (50 - dy * 50).toFixed(1);
  const x2 = (50 + dx * 50).toFixed(1);
  const y2 = (50 + dy * 50).toFixed(1);
  const stops = grad.stops
    .map((s) => `<stop offset="${s.posPct.toFixed(1)}%" stop-color="${escapeAttr(s.color)}" />`)
    .join('');
  return `<linearGradient id="${escapeAttr(id)}" x1="${x1}%" y1="${y1}%" x2="${x2}%" y2="${y2}%">${stops}</linearGradient>`;
}

function buildGeometryPath(
  prst: string,
  w: number,
  h: number,
  adj: Record<string, number> | undefined,
): { d: string; isOpenPath: boolean } {
  const minDim = Math.max(1, Math.min(w, h));
  const f = (n: number) => Number(n.toFixed(2));
  const adjFrac = (name: string, defFrac: number) => {
    const raw = adj?.[name];
    return raw !== undefined ? Math.max(0, Math.min(1, raw / 100000)) : defFrac;
  };

  if (
    prst === 'line' ||
    prst === 'straightConnector1'
  ) {
    return { d: `M 0 0 L ${f(w)} ${f(h)}`, isOpenPath: true };
  }
  if (prst === 'bentConnector2') {
    return { d: `M 0 0 L ${f(w)} 0 L ${f(w)} ${f(h)}`, isOpenPath: true };
  }
  if (prst === 'bentConnector3') {
    const midX = w * adjFrac('adj1', 0.5);
    return { d: `M 0 0 L ${f(midX)} 0 L ${f(midX)} ${f(h)} L ${f(w)} ${f(h)}`, isOpenPath: true };
  }
  if (prst === 'bentConnector4') {
    const midX = w * adjFrac('adj1', 0.5);
    const midY = h * adjFrac('adj2', 0.5);
    return {
      d: `M 0 0 L ${f(midX)} 0 L ${f(midX)} ${f(midY)} L ${f(w)} ${f(midY)} L ${f(w)} ${f(h)}`,
      isOpenPath: true,
    };
  }
  if (prst === 'curvedConnector2') {
    return { d: `M 0 0 Q ${f(w)} 0 ${f(w)} ${f(h)}`, isOpenPath: true };
  }
  if (prst === 'curvedConnector3' || prst === 'curvedConnector4') {
    const midX = w * adjFrac('adj1', 0.5);
    return { d: `M 0 0 C ${f(midX)} 0 ${f(midX)} ${f(h)} ${f(w)} ${f(h)}`, isOpenPath: true };
  }

  if (prst === 'leftBrace') {
    const tip = Math.min(w * 0.45, Math.max(6, minDim * 0.25));
    const qy = adjFrac('adj1', 0.12) * h;
    const midY = h * adjFrac('adj2', 0.5);
    return {
      d: [
        `M ${f(w)} 0`,
        `C ${f(w - tip)} 0 ${f(w * 0.5)} ${f(qy * 0.3)} ${f(w * 0.5)} ${f(Math.max(qy, h * 0.15))}`,
        `L ${f(w * 0.5)} ${f(Math.max(h * 0.15, midY - qy))}`,
        `C ${f(w * 0.5)} ${f(midY - qy * 0.25)} ${f(tip * 0.35)} ${f(midY)} 0 ${f(midY)}`,
        `C ${f(tip * 0.35)} ${f(midY)} ${f(w * 0.5)} ${f(midY + qy * 0.25)} ${f(w * 0.5)} ${f(Math.min(h * 0.85, midY + qy))}`,
        `L ${f(w * 0.5)} ${f(Math.min(h - qy, h * 0.85))}`,
        `C ${f(w * 0.5)} ${f(h - qy * 0.3)} ${f(w - tip)} ${f(h)} ${f(w)} ${f(h)}`,
      ].join(' '),
      isOpenPath: true,
    };
  }
  if (prst === 'rightBrace') {
    const tip = Math.min(w * 0.45, Math.max(6, minDim * 0.25));
    const qy = adjFrac('adj1', 0.12) * h;
    const midY = h * adjFrac('adj2', 0.5);
    return {
      d: [
        `M 0 0`,
        `C ${f(tip)} 0 ${f(w * 0.5)} ${f(qy * 0.3)} ${f(w * 0.5)} ${f(Math.max(qy, h * 0.15))}`,
        `L ${f(w * 0.5)} ${f(Math.max(h * 0.15, midY - qy))}`,
        `C ${f(w * 0.5)} ${f(midY - qy * 0.25)} ${f(w - tip * 0.35)} ${f(midY)} ${f(w)} ${f(midY)}`,
        `C ${f(w - tip * 0.35)} ${f(midY)} ${f(w * 0.5)} ${f(midY + qy * 0.25)} ${f(w * 0.5)} ${f(Math.min(h * 0.85, midY + qy))}`,
        `L ${f(w * 0.5)} ${f(Math.min(h - qy, h * 0.85))}`,
        `C ${f(w * 0.5)} ${f(h - qy * 0.3)} ${f(tip)} ${f(h)} 0 ${f(h)}`,
      ].join(' '),
      isOpenPath: true,
    };
  }
  if (prst === 'upBrace') {
    const qx = adjFrac('adj1', 0.1) * w;
    const midX = w * adjFrac('adj2', 0.5);
    return {
      d: [
        `M 0 ${f(h)}`,
        `C 0 ${f(h * 0.55)} ${f(qx * 0.3)} ${f(h * 0.5)} ${f(Math.max(qx, w * 0.1))} ${f(h * 0.5)}`,
        `L ${f(Math.max(w * 0.1, midX - qx))} ${f(h * 0.5)}`,
        `C ${f(midX - qx * 0.25)} ${f(h * 0.5)} ${f(midX)} ${f(h * 0.25)} ${f(midX)} 0`,
        `C ${f(midX)} ${f(h * 0.25)} ${f(midX + qx * 0.25)} ${f(h * 0.5)} ${f(Math.min(w * 0.9, midX + qx))} ${f(h * 0.5)}`,
        `L ${f(Math.min(w - qx, w * 0.9))} ${f(h * 0.5)}`,
        `C ${f(w - qx * 0.3)} ${f(h * 0.5)} ${f(w)} ${f(h * 0.55)} ${f(w)} ${f(h)}`,
      ].join(' '),
      isOpenPath: true,
    };
  }
  if (prst === 'downBrace') {
    const qx = adjFrac('adj1', 0.1) * w;
    const midX = w * adjFrac('adj2', 0.5);
    return {
      d: [
        `M 0 0`,
        `C 0 ${f(h * 0.45)} ${f(qx * 0.3)} ${f(h * 0.5)} ${f(Math.max(qx, w * 0.1))} ${f(h * 0.5)}`,
        `L ${f(Math.max(w * 0.1, midX - qx))} ${f(h * 0.5)}`,
        `C ${f(midX - qx * 0.25)} ${f(h * 0.5)} ${f(midX)} ${f(h * 0.75)} ${f(midX)} ${f(h)}`,
        `C ${f(midX)} ${f(h * 0.75)} ${f(midX + qx * 0.25)} ${f(h * 0.5)} ${f(Math.min(w * 0.9, midX + qx))} ${f(h * 0.5)}`,
        `L ${f(Math.min(w - qx, w * 0.9))} ${f(h * 0.5)}`,
        `C ${f(w - qx * 0.3)} ${f(h * 0.5)} ${f(w)} ${f(h * 0.45)} ${f(w)} 0`,
      ].join(' '),
      isOpenPath: true,
    };
  }
  if (prst === 'bracePair') {
    const left = buildGeometryPath('leftBrace', w * 0.22, h, adj).d;
    const right = buildGeometryPath('rightBrace', w * 0.22, h, adj).d.replace(
      /([MLC]\s*)([\d.-]+)/g,
      (_m, cmd, xVal) => `${cmd}${f(Number(xVal) + w * 0.78)}`,
    );
    return { d: `${left} ${right}`, isOpenPath: true };
  }
  if (prst === 'leftBracket') {
    const rx = Math.min(w * 0.9, Math.max(4, minDim * 0.18));
    return {
      d: `M ${f(w)} 0 Q 0 0 0 ${f(rx)} L 0 ${f(h - rx)} Q 0 ${f(h)} ${f(w)} ${f(h)}`,
      isOpenPath: true,
    };
  }
  if (prst === 'rightBracket') {
    const rx = Math.min(w * 0.9, Math.max(4, minDim * 0.18));
    return {
      d: `M 0 0 Q ${f(w)} 0 ${f(w)} ${f(rx)} L ${f(w)} ${f(h - rx)} Q ${f(w)} ${f(h)} 0 ${f(h)}`,
      isOpenPath: true,
    };
  }
  if (prst === 'bracketPair') {
    const rx = Math.min(w * 0.2, Math.max(4, minDim * 0.14));
    return {
      d: `M ${f(rx)} 0 L 0 0 L 0 ${f(h)} L ${f(rx)} ${f(h)} M ${f(w - rx)} 0 L ${f(w)} 0 L ${f(w)} ${f(h)} L ${f(w - rx)} ${f(h)}`,
      isOpenPath: true,
    };
  }

  if (prst === 'ellipse' || prst === 'oval' || prst === 'flowChartConnector') {
    const rx = w / 2;
    const ry = h / 2;
    return {
      d: `M ${f(rx)} 0 A ${f(rx)} ${f(ry)} 0 1 0 ${f(rx)} ${f(h)} A ${f(rx)} ${f(ry)} 0 1 0 ${f(rx)} 0 Z`,
      isOpenPath: false,
    };
  }

  if (
    prst === 'roundRect' ||
    prst === 'round1Rect' ||
    prst === 'round2SameRect' ||
    prst === 'round2DiagRect' ||
    prst === 'flowChartAlternateProcess' ||
    prst === 'flowChartTerminator'
  ) {
    const defAdj = prst === 'flowChartTerminator' ? 0.5 : 0.16667;
    const frac = prst === 'flowChartTerminator' ? 0.5 : adjFrac('adj', adjFrac('adj1', defAdj));
    const r = Math.min(w / 2, h / 2, minDim * frac);
    if (prst === 'round1Rect') {
      return {
        d: `M 0 0 L ${f(w - r)} 0 Q ${f(w)} 0 ${f(w)} ${f(r)} L ${f(w)} ${f(h)} L 0 ${f(h)} Z`,
        isOpenPath: false,
      };
    }
    if (prst === 'round2SameRect') {
      return {
        d: `M ${f(r)} 0 L ${f(w - r)} 0 Q ${f(w)} 0 ${f(w)} ${f(r)} L ${f(w)} ${f(h)} L 0 ${f(h)} L 0 ${f(r)} Q 0 0 ${f(r)} 0 Z`,
        isOpenPath: false,
      };
    }
    if (prst === 'round2DiagRect') {
      return {
        d: `M ${f(r)} 0 L ${f(w)} 0 L ${f(w)} ${f(h - r)} Q ${f(w)} ${f(h)} ${f(w - r)} ${f(h)} L 0 ${f(h)} L 0 ${f(r)} Q 0 0 ${f(r)} 0 Z`,
        isOpenPath: false,
      };
    }
    return {
      d: `M ${f(r)} 0 L ${f(w - r)} 0 Q ${f(w)} 0 ${f(w)} ${f(r)} L ${f(w)} ${f(h - r)} Q ${f(w)} ${f(h)} ${f(w - r)} ${f(h)} L ${f(r)} ${f(h)} Q 0 ${f(h)} 0 ${f(h - r)} L 0 ${f(r)} Q 0 0 ${f(r)} 0 Z`,
      isOpenPath: false,
    };
  }

  if (prst === 'snip1Rect') {
    const s = Math.min(w / 2, h / 2, minDim * adjFrac('adj', 0.16667));
    return { d: `M 0 0 L ${f(w - s)} 0 L ${f(w)} ${f(s)} L ${f(w)} ${f(h)} L 0 ${f(h)} Z`, isOpenPath: false };
  }
  if (prst === 'snip2SameRect') {
    const s = Math.min(w / 2, h / 2, minDim * adjFrac('adj1', 0.16667));
    return {
      d: `M ${f(s)} 0 L ${f(w - s)} 0 L ${f(w)} ${f(s)} L ${f(w)} ${f(h)} L 0 ${f(h)} L 0 ${f(s)} Z`,
      isOpenPath: false,
    };
  }

  if (prst === 'rightArrow') {
    const headLen = Math.min(w, minDim * adjFrac('adj2', 0.5));
    const shaftHalf = (h * adjFrac('adj1', 0.5)) / 2;
    const cy = h / 2;
    const xB = w - headLen;
    return {
      d: `M 0 ${f(cy - shaftHalf)} L ${f(xB)} ${f(cy - shaftHalf)} L ${f(xB)} 0 L ${f(w)} ${f(cy)} L ${f(xB)} ${f(h)} L ${f(xB)} ${f(cy + shaftHalf)} L 0 ${f(cy + shaftHalf)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'leftArrow') {
    const headLen = Math.min(w, minDim * adjFrac('adj2', 0.5));
    const shaftHalf = (h * adjFrac('adj1', 0.5)) / 2;
    const cy = h / 2;
    return {
      d: `M 0 ${f(cy)} L ${f(headLen)} 0 L ${f(headLen)} ${f(cy - shaftHalf)} L ${f(w)} ${f(cy - shaftHalf)} L ${f(w)} ${f(cy + shaftHalf)} L ${f(headLen)} ${f(cy + shaftHalf)} L ${f(headLen)} ${f(h)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'upArrow') {
    const headLen = Math.min(h, minDim * adjFrac('adj2', 0.5));
    const shaftHalf = (w * adjFrac('adj1', 0.5)) / 2;
    const cx = w / 2;
    return {
      d: `M ${f(cx)} 0 L ${f(w)} ${f(headLen)} L ${f(cx + shaftHalf)} ${f(headLen)} L ${f(cx + shaftHalf)} ${f(h)} L ${f(cx - shaftHalf)} ${f(h)} L ${f(cx - shaftHalf)} ${f(headLen)} L 0 ${f(headLen)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'downArrow') {
    const headLen = Math.min(h, minDim * adjFrac('adj2', 0.5));
    const shaftHalf = (w * adjFrac('adj1', 0.5)) / 2;
    const cx = w / 2;
    const yB = h - headLen;
    return {
      d: `M ${f(cx - shaftHalf)} 0 L ${f(cx + shaftHalf)} 0 L ${f(cx + shaftHalf)} ${f(yB)} L ${f(w)} ${f(yB)} L ${f(cx)} ${f(h)} L 0 ${f(yB)} L ${f(cx - shaftHalf)} ${f(yB)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'leftRightArrow') {
    const headLen = Math.min(w * 0.45, minDim * adjFrac('adj2', 0.4));
    const shaftHalf = (h * adjFrac('adj1', 0.5)) / 2;
    const cy = h / 2;
    return {
      d: `M 0 ${f(cy)} L ${f(headLen)} 0 L ${f(headLen)} ${f(cy - shaftHalf)} L ${f(w - headLen)} ${f(cy - shaftHalf)} L ${f(w - headLen)} 0 L ${f(w)} ${f(cy)} L ${f(w - headLen)} ${f(h)} L ${f(w - headLen)} ${f(cy + shaftHalf)} L ${f(headLen)} ${f(cy + shaftHalf)} L ${f(headLen)} ${f(h)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'upDownArrow') {
    const headLen = Math.min(h * 0.45, minDim * adjFrac('adj2', 0.4));
    const shaftHalf = (w * adjFrac('adj1', 0.5)) / 2;
    const cx = w / 2;
    return {
      d: `M ${f(cx)} 0 L ${f(w)} ${f(headLen)} L ${f(cx + shaftHalf)} ${f(headLen)} L ${f(cx + shaftHalf)} ${f(h - headLen)} L ${f(w)} ${f(h - headLen)} L ${f(cx)} ${f(h)} L 0 ${f(h - headLen)} L ${f(cx - shaftHalf)} ${f(h - headLen)} L ${f(cx - shaftHalf)} ${f(headLen)} L 0 ${f(headLen)} Z`,
      isOpenPath: false,
    };
  }

  if (prst === 'chevron') {
    const tip = Math.min(w * 0.85, minDim * adjFrac('adj', 0.5));
    return {
      d: `M 0 0 L ${f(w - tip)} 0 L ${f(w)} ${f(h / 2)} L ${f(w - tip)} ${f(h)} L 0 ${f(h)} L ${f(tip)} ${f(h / 2)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'homePlate' || prst === 'pentagon') {
    const tip = Math.min(w * 0.85, minDim * adjFrac('adj', 0.5));
    return {
      d: `M 0 0 L ${f(w - tip)} 0 L ${f(w)} ${f(h / 2)} L ${f(w - tip)} ${f(h)} L 0 ${f(h)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'notchedRightArrow') {
    const headLen = Math.min(w * 0.7, minDim * adjFrac('adj2', 0.45));
    const shaftHalf = (h * adjFrac('adj1', 0.5)) / 2;
    const cy = h / 2;
    const notch = Math.min(w * 0.25, headLen * 0.5);
    return {
      d: `M 0 ${f(cy - shaftHalf)} L ${f(w - headLen)} ${f(cy - shaftHalf)} L ${f(w - headLen)} 0 L ${f(w)} ${f(cy)} L ${f(w - headLen)} ${f(h)} L ${f(w - headLen)} ${f(cy + shaftHalf)} L 0 ${f(cy + shaftHalf)} L ${f(notch)} ${f(cy)} Z`,
      isOpenPath: false,
    };
  }

  if (prst === 'triangle') {
    const apex = w * adjFrac('adj', 0.5);
    return { d: `M ${f(apex)} 0 L ${f(w)} ${f(h)} L 0 ${f(h)} Z`, isOpenPath: false };
  }
  if (prst === 'rtTriangle') {
    return { d: `M 0 0 L ${f(w)} ${f(h)} L 0 ${f(h)} Z`, isOpenPath: false };
  }
  if (prst === 'diamond' || prst === 'flowChartDecision') {
    return { d: `M ${f(w / 2)} 0 L ${f(w)} ${f(h / 2)} L ${f(w / 2)} ${f(h)} L 0 ${f(h / 2)} Z`, isOpenPath: false };
  }
  if (prst === 'parallelogram' || prst === 'flowChartData') {
    const dx = Math.min(w * 0.45, minDim * adjFrac('adj', 0.25));
    return { d: `M ${f(dx)} 0 L ${f(w)} 0 L ${f(w - dx)} ${f(h)} L 0 ${f(h)} Z`, isOpenPath: false };
  }
  if (prst === 'trapezoid') {
    const dx = Math.min(w * 0.45, minDim * adjFrac('adj', 0.25));
    return { d: `M ${f(dx)} 0 L ${f(w - dx)} 0 L ${f(w)} ${f(h)} L 0 ${f(h)} Z`, isOpenPath: false };
  }
  if (prst === 'hexagon') {
    const dx = Math.min(w * 0.45, minDim * adjFrac('adj', 0.25));
    return {
      d: `M ${f(dx)} 0 L ${f(w - dx)} 0 L ${f(w)} ${f(h / 2)} L ${f(w - dx)} ${f(h)} L ${f(dx)} ${f(h)} L 0 ${f(h / 2)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'octagon') {
    const d = minDim * adjFrac('adj', 0.29289);
    return {
      d: `M ${f(d)} 0 L ${f(w - d)} 0 L ${f(w)} ${f(d)} L ${f(w)} ${f(h - d)} L ${f(w - d)} ${f(h)} L ${f(d)} ${f(h)} L 0 ${f(h - d)} L 0 ${f(d)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'plus') {
    const arm = Math.min(w / 2, h / 2, minDim * adjFrac('adj', 0.25));
    return {
      d: `M ${f(arm)} 0 L ${f(w - arm)} 0 L ${f(w - arm)} ${f(arm)} L ${f(w)} ${f(arm)} L ${f(w)} ${f(h - arm)} L ${f(w - arm)} ${f(h - arm)} L ${f(w - arm)} ${f(h)} L ${f(arm)} ${f(h)} L ${f(arm)} ${f(h - arm)} L 0 ${f(h - arm)} L 0 ${f(arm)} L ${f(arm)} ${f(arm)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'minus') {
    const barH = h * adjFrac('adj1', 0.25);
    const y1 = (h - barH) / 2;
    const y2 = y1 + barH;
    return { d: `M 0 ${f(y1)} L ${f(w)} ${f(y1)} L ${f(w)} ${f(y2)} L 0 ${f(y2)} Z`, isOpenPath: false };
  }
  if (prst === 'star4' || prst === 'star5') {
    const n = prst === 'star4' ? 4 : 5;
    const outerRx = w / 2;
    const outerRy = h / 2;
    const innerRatio = prst === 'star4' ? adjFrac('adj', 0.35) : adjFrac('adj', 0.382);
    const pts: string[] = [];
    for (let i = 0; i < n * 2; i++) {
      const ang = -Math.PI / 2 + (i * Math.PI) / n;
      const r = i % 2 === 0 ? 1 : innerRatio;
      const px = w / 2 + outerRx * r * Math.cos(ang);
      const py = h / 2 + outerRy * r * Math.sin(ang);
      pts.push(`${i === 0 ? 'M' : 'L'} ${f(px)} ${f(py)}`);
    }
    return { d: `${pts.join(' ')} Z`, isOpenPath: false };
  }
  if (prst === 'cloud') {
    return {
      d: `M ${f(w * 0.25)} ${f(h * 0.8)} C ${f(w * 0.05)} ${f(h * 0.8)} 0 ${f(h * 0.5)} ${f(w * 0.16)} ${f(h * 0.42)} C ${f(w * 0.12)} ${f(h * 0.18)} ${f(w * 0.36)} ${f(h * 0.08)} ${f(w * 0.48)} ${f(h * 0.2)} C ${f(w * 0.6)} ${f(h * 0.05)} ${f(w * 0.84)} ${f(h * 0.16)} ${f(w * 0.82)} ${f(h * 0.38)} C ${f(w)} ${f(h * 0.44)} ${f(w * 0.96)} ${f(h * 0.8)} ${f(w * 0.76)} ${f(h * 0.8)} Z`,
      isOpenPath: false,
    };
  }
  if (prst === 'can') {
    const ry = Math.min(h * 0.2, minDim * adjFrac('adj', 0.15));
    return {
      d: `M 0 ${f(ry)} A ${f(w / 2)} ${f(ry)} 0 1 1 ${f(w)} ${f(ry)} L ${f(w)} ${f(h - ry)} A ${f(w / 2)} ${f(ry)} 0 1 1 0 ${f(h - ry)} Z M 0 ${f(ry)} A ${f(w / 2)} ${f(ry)} 0 0 0 ${f(w)} ${f(ry)}`,
      isOpenPath: false,
    };
  }
  if (prst === 'wedgeRectCallout' || prst === 'wedgeRoundRectCallout' || prst === 'wedgeEllipseCallout') {
    const rx = prst === 'wedgeRoundRectCallout' ? Math.min(w * 0.15, h * 0.15, 14) : 0;
    const tipX = Math.max(0, Math.min(w, w * (0.5 + (adj?.adj1 ?? -20000) / 100000)));
    const tipY = Math.max(h, h + h * 0.22);
    if (prst === 'wedgeEllipseCallout') {
      return {
        d: `M ${f(w * 0.35)} ${f(h * 0.95)} A ${f(w / 2)} ${f(h / 2)} 0 1 1 ${f(w * 0.48)} ${f(h * 0.98)} L ${f(tipX)} ${f(tipY)} Z`,
        isOpenPath: false,
      };
    }
    return {
      d: `M ${f(rx)} 0 L ${f(w - rx)} 0 Q ${f(w)} 0 ${f(w)} ${f(rx)} L ${f(w)} ${f(h - rx)} Q ${f(w)} ${f(h)} ${f(w - rx)} ${f(h)} L ${f(w * 0.45)} ${f(h)} L ${f(tipX)} ${f(tipY)} L ${f(w * 0.3)} ${f(h)} L ${f(rx)} ${f(h)} Q 0 ${f(h)} 0 ${f(h - rx)} L 0 ${f(rx)} Q 0 0 ${f(rx)} 0 Z`,
      isOpenPath: false,
    };
  }

  return { d: `M 0 0 L ${f(w)} 0 L ${f(w)} ${f(h)} L 0 ${f(h)} Z`, isOpenPath: false };
}

export function renderVectorShapeSvg(
  shape: SlideShapeSvgInput,
  boxW: number,
  boxH: number,
  uidPrefix: string,
): string {
  const w = Math.max(0, boxW);
  const h = Math.max(0, boxH);
  const hasStroke = Boolean(shape.strokeColor);
  const strokePx = hasStroke ? Math.max(0.75, (shape.strokeWidthPt ?? 1) * (96 / 72)) : 0;
  const hasFill = Boolean(shape.fillGradient || shape.fillCss || shape.fillHex);

  if (!hasFill && !hasStroke && !shape.svgPath) return '';

  const prst = shape.prstGeom || (shape.kind === 'connector' ? 'straightConnector1' : 'rect');
  const isConnectorOrLine =
    shape.kind === 'connector' ||
    prst === 'line' ||
    prst === 'straightConnector1' ||
    prst.includes('Connector') ||
    prst.includes('Brace') ||
    prst.includes('Bracket');

  if ((w <= 0.1 && h <= 0.1) && !shape.svgPath) return '';

  const svgPad = isConnectorOrLine ? Math.max(12, Math.ceil(strokePx * 4)) : Math.max(4, Math.ceil(strokePx * 1.5));
  const vbW = w + svgPad * 2;
  const vbH = h + svgPad * 2;

  const defs: string[] = [];
  let fillAttr = 'none';
  if (!isConnectorOrLine || !buildGeometryPath(prst, w, h, shape.adjustValues).isOpenPath) {
    if (shape.fillGradient && shape.fillGradient.stops.length > 0) {
      const gradId = `${uidPrefix}-grad`;
      defs.push(buildGradientDef(gradId, shape.fillGradient));
      fillAttr = `url(#${gradId})`;
    } else if (shape.fillCss || shape.fillHex) {
      fillAttr = shape.fillCss || shape.fillHex || 'none';
    }
  }

  let strokeAttr = 'none';
  let dashAttr = '';
  let markerAttrs = '';
  if (hasStroke && shape.strokeColor) {
    strokeAttr = escapeAttr(shape.strokeColor);
    if (shape.strokeDash === 'dash') {
      dashAttr = ` stroke-dasharray="${(strokePx * 4).toFixed(1)} ${(strokePx * 2.5).toFixed(1)}"`;
    } else if (shape.strokeDash === 'dot') {
      dashAttr = ` stroke-dasharray="${strokePx.toFixed(1)} ${(strokePx * 2).toFixed(1)}"`;
    } else if (shape.strokeDash === 'dashDot') {
      dashAttr = ` stroke-dasharray="${(strokePx * 4).toFixed(1)} ${(strokePx * 2).toFixed(1)} ${strokePx.toFixed(1)} ${(strokePx * 2).toFixed(1)}"`;
    }

    if (shape.headEnd && shape.headEnd !== 'none') {
      const mid = `${uidPrefix}-head`;
      const mDef = buildMarkerDef(mid, shape.headEnd, shape.strokeColor, strokePx);
      if (mDef) {
        defs.push(mDef);
        markerAttrs += ` marker-start="url(#${escapeAttr(mid)})"`;
      }
    }
    if (shape.tailEnd && shape.tailEnd !== 'none') {
      const mid = `${uidPrefix}-tail`;
      const mDef = buildMarkerDef(mid, shape.tailEnd, shape.strokeColor, strokePx);
      if (mDef) {
        defs.push(mDef);
        markerAttrs += ` marker-end="url(#${escapeAttr(mid)})"`;
      }
    }
  }

  const flipX = shape.flipH ? -1 : 1;
  const flipY = shape.flipV ? -1 : 1;
  const tx = shape.flipH ? w : 0;
  const ty = shape.flipV ? h : 0;
  const gTransform = shape.flipH || shape.flipV ? ` transform="translate(${tx.toFixed(2)}, ${ty.toFixed(2)}) scale(${flipX}, ${flipY})"` : '';

  let geomNode = '';
  if (shape.svgPath && shape.svgViewBox) {
    geomNode = `<svg x="0" y="0" width="${Math.max(1, w).toFixed(2)}" height="${Math.max(1, h).toFixed(2)}" viewBox="${escapeAttr(shape.svgViewBox)}" preserveAspectRatio="none" overflow="visible"><path d="${escapeAttr(shape.svgPath)}" fill="${escapeAttr(fillAttr)}" stroke="${strokeAttr}" stroke-width="${strokePx.toFixed(2)}" vector-effect="non-scaling-stroke" stroke-linejoin="round" stroke-linecap="round"${dashAttr}${markerAttrs} /></svg>`;
  } else {
    const geom = buildGeometryPath(prst, w, h, shape.adjustValues);
    const effectiveFill = geom.isOpenPath ? 'none' : fillAttr;
    geomNode = `<path d="${geom.d}" fill="${escapeAttr(effectiveFill)}" stroke="${strokeAttr}" stroke-width="${strokePx.toFixed(2)}" stroke-linejoin="round" stroke-linecap="round"${dashAttr}${markerAttrs} />`;
  }

  const defsBlock = defs.length > 0 ? `<defs>${defs.join('')}</defs>` : '';
  return `<svg class="slide-shape-svg" style="left:${-svgPad}px;top:${-svgPad}px;width:${vbW.toFixed(2)}px;height:${vbH.toFixed(2)}px;overflow:visible;" viewBox="${-svgPad} ${-svgPad} ${vbW.toFixed(2)} ${vbH.toFixed(2)}">${defsBlock}<g${gTransform}>${geomNode}</g></svg>`;
}
