// SVG 1.1 / SVG 2 — a vector picture read INTO the same primitives an EMF or
// WMF picture is (see picture.ts), so a Word file's `asvg:svgBlip` (Office's
// 2016 SVG extension, §20.1.8.14's blip with its SVG twin) draws as vectors
// wherever a metafile does: the PDF, the page pictures, the HTML.
//
// document-kit addition (not in reamkit). Read is the static subset a chart or
// a diagram is drawn with: `svg` (nested, with its viewport), `g`, `a`,
// `switch`, `path`, `rect`, `circle`, `ellipse`, `line`, `polyline`,
// `polygon`, `text` with `tspan`, and `image` holding a PNG data URL;
// presentation attributes and `style` declarations, inherited as SVG has them;
// every `transform`. What it leaves out is named in `skipped`: gradients and
// patterns (painted in their first stop's colour where one can be found),
// clipping, masks, filters, `use`, CSS in `<style>` and fonts. Opacity has no
// counterpart in the primitives, so a translucent paint is composited over
// white paper, the page it is drawn on.

import { XMLParser } from 'fast-xml-parser';

import { arcToBeziers } from '../arc-to-bezier';
import type { PathSegment, StrokeStyle, VectorPath } from '../vector';
import type { MetaPicture, PicturePrim } from './picture';

type Node = Record<string, unknown>;
/** A 2D affine matrix `[a, b, c, d, e, f]`: x' = a·x + c·y + e, y' = b·x + d·y + f. */
type Matrix = readonly [number, number, number, number, number, number];

const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '',
  preserveOrder: true,
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  htmlEntities: true,
  maxNestedTags: 1000,
});

const decoder = new TextDecoder('utf-8');

/** Whether the bytes are an SVG document: its root element, after any prolog, is `svg`. */
export function isSvg(bytes: Uint8Array): boolean {
  if (bytes.length < 5) return false;
  let head = decoder.decode(bytes.subarray(0, Math.min(bytes.length, 4096)));
  if (head.charCodeAt(0) === 0xfeff) head = head.slice(1);
  // The prolog: an XML declaration, comments, processing instructions, a DOCTYPE.
  head = head.replace(/^(\s+|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE[^>[]*(\[[\s\S]*?\])?\s*>)*/i, '');
  return /^<(\w+:)?svg[\s>/]/.test(head);
}

/* ------------------------------------------------------------------ tree helpers */

function tagOf(node: Node): string | undefined {
  for (const key of Object.keys(node)) if (key !== ':@' && key !== '#text') return key;
  return undefined;
}
function localName(tag: string): string {
  const i = tag.indexOf(':');
  return i < 0 ? tag : tag.slice(i + 1);
}
function childrenOf(node: Node): ReadonlyArray<Node> {
  const tag = tagOf(node);
  const list = tag ? node[tag] : undefined;
  return Array.isArray(list) ? (list as Array<Node>) : [];
}
function attrsOf(node: Node): Record<string, string> {
  const raw = node[':@'];
  const out: Record<string, string> = {};
  if (!raw || typeof raw !== 'object') return out;
  for (const [key, value] of Object.entries(raw as Record<string, unknown>)) {
    if (typeof value === 'string') out[key.startsWith('xlink:') ? key.slice(6) : key] = value;
  }
  return out;
}
function textOf(node: Node): string {
  const t = node['#text'];
  return typeof t === 'string' ? t : typeof t === 'number' ? String(t) : '';
}

/* ------------------------------------------------------------------ numbers and units */

const NUMBER = /[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/g;

function numbers(text: string | undefined): Array<number> {
  return text ? (text.match(NUMBER) ?? []).map(Number) : [];
}

const UNIT: Record<string, number> = { px: 1, pt: 4 / 3, pc: 16, mm: 96 / 25.4, cm: 96 / 2.54, in: 96 };

/** A length in user units; `%` of `reference`; `em` of `fontSize`. */
function length(text: string | undefined, reference: number, fontSize = 16, fallback = 0): number {
  if (text === undefined) return fallback;
  const m = /^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*([a-z%]*)\s*$/i.exec(text);
  if (!m) return fallback;
  const value = Number(m[1]);
  const unit = (m[2] ?? '').toLowerCase();
  if (unit === '%') return (value / 100) * reference;
  if (unit === 'em') return value * fontSize;
  if (unit === 'ex') return value * fontSize * 0.5;
  return value * (UNIT[unit] ?? 1);
}

/* ------------------------------------------------------------------ transforms */

function multiply(m: Matrix, n: Matrix): Matrix {
  return [
    m[0] * n[0] + m[2] * n[1],
    m[1] * n[0] + m[3] * n[1],
    m[0] * n[2] + m[2] * n[3],
    m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4],
    m[1] * n[4] + m[3] * n[5] + m[5],
  ];
}

/** SVG's `transform` list, composed left to right. */
export function parseTransform(text: string | undefined): Matrix {
  let m: Matrix = IDENTITY;
  if (!text) return m;
  const re = /(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)/g;
  for (let hit = re.exec(text); hit; hit = re.exec(text)) {
    const v = numbers(hit[2]);
    let t: Matrix = IDENTITY;
    switch (hit[1]) {
      case 'matrix':
        if (v.length >= 6) t = [v[0]!, v[1]!, v[2]!, v[3]!, v[4]!, v[5]!];
        break;
      case 'translate':
        t = [1, 0, 0, 1, v[0] ?? 0, v[1] ?? 0];
        break;
      case 'scale':
        t = [v[0] ?? 1, 0, 0, v[1] ?? v[0] ?? 1, 0, 0];
        break;
      case 'rotate': {
        const a = ((v[0] ?? 0) * Math.PI) / 180;
        const r: Matrix = [Math.cos(a), Math.sin(a), -Math.sin(a), Math.cos(a), 0, 0];
        const cx = v[1] ?? 0;
        const cy = v[2] ?? 0;
        t = multiply(multiply([1, 0, 0, 1, cx, cy], r), [1, 0, 0, 1, -cx, -cy]);
        break;
      }
      case 'skewX':
        t = [1, 0, Math.tan(((v[0] ?? 0) * Math.PI) / 180), 1, 0, 0];
        break;
      case 'skewY':
        t = [1, Math.tan(((v[0] ?? 0) * Math.PI) / 180), 0, 1, 0, 0];
        break;
    }
    m = multiply(m, t);
  }
  return m;
}

function apply(m: Matrix, x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}
/** How much the matrix scales a length, on average over directions. */
function scaleOf(m: Matrix): number {
  return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])) || 1;
}

/* ------------------------------------------------------------------ colours */

const NAMED: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00',
  gray: '808080', grey: '808080', silver: 'C0C0C0', maroon: '800000', purple: '800080', fuchsia: 'FF00FF',
  magenta: 'FF00FF', lime: '00FF00', olive: '808000', navy: '000080', teal: '008080', aqua: '00FFFF',
  cyan: '00FFFF', orange: 'FFA500', darkgray: 'A9A9A9', darkgrey: 'A9A9A9', lightgray: 'D3D3D3',
  lightgrey: 'D3D3D3', dimgray: '696969', dimgrey: '696969', gainsboro: 'DCDCDC', whitesmoke: 'F5F5F5',
  steelblue: '4682B4', darkblue: '00008B', darkred: '8B0000', darkgreen: '006400', brown: 'A52A2A',
  pink: 'FFC0CB', gold: 'FFD700', indigo: '4B0082', violet: 'EE82EE', tomato: 'FF6347', coral: 'FF7F50',
  salmon: 'FA8072', tan: 'D2B48C', beige: 'F5F5DC', ivory: 'FFFFF0', khaki: 'F0E68C', crimson: 'DC143C',
  firebrick: 'B22222', orangered: 'FF4500', skyblue: '87CEEB', lightblue: 'ADD8E6', slategray: '708090',
  slategrey: '708090', darkorange: 'FF8C00', seagreen: '2E8B57', forestgreen: '228B22', royalblue: '4169E1',
};

interface Colour {
  readonly hex: string;
  readonly alpha: number;
}

const hex2 = (n: number): string => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0');

function channel(text: string): number {
  const t = text.trim();
  return t.endsWith('%') ? (Number.parseFloat(t) / 100) * 255 : Number.parseFloat(t);
}

/** A paint's colour; `null` for none; `undefined` when it cannot be read (the caller decides). */
function parseColour(text: string, current: Colour | null): Colour | null | undefined {
  const t = text.trim().toLowerCase();
  if (t === 'none' || t === 'transparent') return null;
  if (t === 'currentcolor') return current;
  if (t.startsWith('#')) {
    const h = t.slice(1);
    if (/^[0-9a-f]{3,4}$/.test(h)) {
      return {
        hex: (h[0]! + h[0] + h[1] + h[1] + h[2] + h[2]).toUpperCase(),
        alpha: h.length === 4 ? Number.parseInt(h[3]! + h[3], 16) / 255 : 1,
      };
    }
    if (/^[0-9a-f]{6}([0-9a-f]{2})?$/.test(h)) {
      return { hex: h.slice(0, 6).toUpperCase(), alpha: h.length === 8 ? Number.parseInt(h.slice(6), 16) / 255 : 1 };
    }
    return undefined;
  }
  const fn = /^rgba?\(([^)]*)\)$/.exec(t);
  if (fn) {
    const parts = fn[1]!.split(/[\s,/]+/).filter(Boolean);
    if (parts.length < 3) return undefined;
    const a = parts[3] === undefined ? 1 : parts[3].endsWith('%') ? Number.parseFloat(parts[3]) / 100 : Number(parts[3]);
    return { hex: (hex2(channel(parts[0]!)) + hex2(channel(parts[1]!)) + hex2(channel(parts[2]!))).toUpperCase(), alpha: Number.isFinite(a) ? a : 1 };
  }
  const named = NAMED[t];
  return named ? { hex: named, alpha: 1 } : undefined;
}

/** A colour painted at `alpha` over white paper. */
function overPaper(hex: string, alpha: number): string {
  if (alpha >= 1) return hex;
  const mix = (i: number): string => hex2(Number.parseInt(hex.slice(i, i + 2), 16) * alpha + 255 * (1 - alpha));
  return (mix(0) + mix(2) + mix(4)).toUpperCase();
}

/* ------------------------------------------------------------------ style */

interface Style {
  fill: string;
  stroke: string;
  color: string;
  strokeWidth: string;
  fillOpacity: number;
  strokeOpacity: number;
  /** `opacity` is not inherited: the product of every group's own. */
  opacity: number;
  fillRule: 'nonzero' | 'evenodd';
  dash: string;
  cap: string;
  join: string;
  fontSize: number;
  fontFamily: string;
  fontWeight: string;
  fontStyle: string;
  anchor: string;
  baseline: string;
  visible: boolean;
}

const ROOT_STYLE: Style = {
  fill: 'black',
  stroke: 'none',
  color: 'black',
  strokeWidth: '1',
  fillOpacity: 1,
  strokeOpacity: 1,
  opacity: 1,
  fillRule: 'nonzero',
  dash: 'none',
  cap: 'butt',
  join: 'miter',
  fontSize: 16,
  fontFamily: '',
  fontWeight: 'normal',
  fontStyle: 'normal',
  anchor: 'start',
  baseline: 'auto',
  visible: true,
};

function declarations(attrs: Record<string, string>): Record<string, string> {
  // Presentation attributes first; a `style` declaration overrides them (SVG 2 §6.6).
  const out: Record<string, string> = { ...attrs };
  for (const part of (attrs.style ?? '').split(';')) {
    const i = part.indexOf(':');
    if (i < 0) continue;
    const key = part.slice(0, i).trim().toLowerCase();
    const value = part.slice(i + 1).replace(/!important/i, '').trim();
    if (key && value) out[key] = value;
  }
  return out;
}

function opacityOf(text: string | undefined, fallback: number): number {
  if (text === undefined) return fallback;
  const v = text.trim().endsWith('%') ? Number.parseFloat(text) / 100 : Number.parseFloat(text);
  return Number.isFinite(v) ? Math.max(0, Math.min(1, v)) : fallback;
}

function inherit(parent: Style, d: Record<string, string>): Style {
  const fontSize = d['font-size'] !== undefined ? length(d['font-size'], parent.fontSize, parent.fontSize, parent.fontSize) : parent.fontSize;
  const weight = d['font-weight'];
  return {
    fill: d.fill ?? parent.fill,
    stroke: d.stroke ?? parent.stroke,
    color: d.color ?? parent.color,
    strokeWidth: d['stroke-width'] ?? parent.strokeWidth,
    fillOpacity: opacityOf(d['fill-opacity'], parent.fillOpacity),
    strokeOpacity: opacityOf(d['stroke-opacity'], parent.strokeOpacity),
    opacity: parent.opacity * opacityOf(d.opacity, 1),
    fillRule: d['fill-rule'] === 'evenodd' ? 'evenodd' : d['fill-rule'] === 'nonzero' ? 'nonzero' : parent.fillRule,
    dash: d['stroke-dasharray'] ?? parent.dash,
    cap: d['stroke-linecap'] ?? parent.cap,
    join: d['stroke-linejoin'] ?? parent.join,
    fontSize,
    fontFamily: d['font-family'] ?? parent.fontFamily,
    fontWeight: weight === 'bolder' ? 'bold' : weight === 'lighter' ? 'normal' : (weight ?? parent.fontWeight),
    fontStyle: d['font-style'] ?? parent.fontStyle,
    anchor: d['text-anchor'] ?? parent.anchor,
    baseline: d['dominant-baseline'] ?? d['alignment-baseline'] ?? parent.baseline,
    visible: d.visibility === 'hidden' || d.visibility === 'collapse' ? false : d.visibility === 'visible' ? true : parent.visible,
  };
}

/* ------------------------------------------------------------------ path data */

/** SVG path data (§9.3) in user units, y down: lines, cubics, quadratics raised to cubics, arcs as cubics. */
export function parsePathData(d: string): Array<Array<PathSegment>> {
  const tokens = d.match(/[MmLlHhVvCcSsQqTtAaZz]|[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/g) ?? [];
  const subpaths: Array<Array<PathSegment>> = [];
  let current: Array<PathSegment> | null = null;
  let x = 0;
  let y = 0;
  let startX = 0;
  let startY = 0;
  let lastCubic: [number, number] | null = null;
  let lastQuad: [number, number] | null = null;
  let command = '';
  let i = 0;
  const num = (): number => Number(tokens[i++]);
  const hasNumber = (): boolean => i < tokens.length && !/^[A-Za-z]$/.test(tokens[i]!);
  const begin = (): Array<PathSegment> => {
    if (!current) {
      current = [{ op: 'move', x, y }];
      subpaths.push(current);
    }
    return current;
  };
  // Arc flags may be written without separators ("a5 5 0 105 5"): read them one character at a time.
  const flag = (): number => {
    const t = tokens[i]!;
    if (t === '0' || t === '1') {
      i++;
      return Number(t);
    }
    tokens[i] = t.slice(1);
    return Number(t[0]);
  };
  while (i < tokens.length) {
    if (/^[A-Za-z]$/.test(tokens[i]!)) command = tokens[i++]!;
    else if (!command) break;
    const rel = command === command.toLowerCase();
    const ox = rel ? x : 0;
    const oy = rel ? y : 0;
    switch (command.toUpperCase()) {
      case 'M': {
        x = ox + num();
        y = oy + num();
        startX = x;
        startY = y;
        current = [{ op: 'move', x, y }];
        subpaths.push(current);
        // Pairs after a moveto are linetos.
        command = rel ? 'l' : 'L';
        lastCubic = lastQuad = null;
        continue;
      }
      case 'L':
        x = ox + num();
        y = oy + num();
        begin().push({ op: 'line', x, y });
        lastCubic = lastQuad = null;
        break;
      case 'H':
        x = ox + num();
        begin().push({ op: 'line', x, y });
        lastCubic = lastQuad = null;
        break;
      case 'V':
        y = oy + num();
        begin().push({ op: 'line', x, y });
        lastCubic = lastQuad = null;
        break;
      case 'C':
      case 'S': {
        let x1: number;
        let y1: number;
        if (command.toUpperCase() === 'C') {
          x1 = ox + num();
          y1 = oy + num();
        } else {
          x1 = lastCubic ? 2 * x - lastCubic[0] : x;
          y1 = lastCubic ? 2 * y - lastCubic[1] : y;
        }
        const x2 = ox + num();
        const y2 = oy + num();
        x = ox + num();
        y = oy + num();
        begin().push({ op: 'cubic', x1, y1, x2, y2, x, y });
        lastCubic = [x2, y2];
        lastQuad = null;
        break;
      }
      case 'Q':
      case 'T': {
        let qx: number;
        let qy: number;
        if (command.toUpperCase() === 'Q') {
          qx = ox + num();
          qy = oy + num();
        } else {
          qx = lastQuad ? 2 * x - lastQuad[0] : x;
          qy = lastQuad ? 2 * y - lastQuad[1] : y;
        }
        const ex = ox + num();
        const ey = oy + num();
        begin().push({
          op: 'cubic',
          x1: x + (2 / 3) * (qx - x),
          y1: y + (2 / 3) * (qy - y),
          x2: ex + (2 / 3) * (qx - ex),
          y2: ey + (2 / 3) * (qy - ey),
          x: ex,
          y: ey,
        });
        x = ex;
        y = ey;
        lastQuad = [qx, qy];
        lastCubic = null;
        break;
      }
      case 'A': {
        const rx = Math.abs(num());
        const ry = Math.abs(num());
        const rotation = num();
        const large = flag();
        const sweep = flag();
        const ex = ox + num();
        const ey = oy + num();
        begin().push(...arcSegments(x, y, rx, ry, rotation, large === 1, sweep === 1, ex, ey));
        x = ex;
        y = ey;
        lastCubic = lastQuad = null;
        break;
      }
      case 'Z':
        if (current) current.push({ op: 'close' });
        x = startX;
        y = startY;
        // A drawing command after a closepath starts from the subpath's start.
        current = null;
        lastCubic = lastQuad = null;
        continue;
      default:
        i++;
        continue;
    }
    if (!hasNumber()) continue;
  }
  return subpaths.filter((s) => s.length > 1);
}

/** SVG's endpoint arc (§B.2.4) as cubics, by its centre parameterisation. */
function arcSegments(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  rotationDeg: number,
  large: boolean,
  sweep: boolean,
  x2: number,
  y2: number,
): Array<PathSegment> {
  if (x1 === x2 && y1 === y2) return [];
  if (rxIn === 0 || ryIn === 0) return [{ op: 'line', x: x2, y: y2 }];
  const phi = (rotationDeg * Math.PI) / 180;
  const cos = Math.cos(phi);
  const sin = Math.sin(phi);
  const dx = (x1 - x2) / 2;
  const dy = (y1 - y2) / 2;
  const xp = cos * dx + sin * dy;
  const yp = -sin * dx + cos * dy;
  let rx = rxIn;
  let ry = ryIn;
  const lambda = (xp * xp) / (rx * rx) + (yp * yp) / (ry * ry);
  if (lambda > 1) {
    rx *= Math.sqrt(lambda);
    ry *= Math.sqrt(lambda);
  }
  const num = rx * rx * ry * ry - rx * rx * yp * yp - ry * ry * xp * xp;
  const den = rx * rx * yp * yp + ry * ry * xp * xp;
  const k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, num / den));
  const cxp = (k * rx * yp) / ry;
  const cyp = (-k * ry * xp) / rx;
  const cx = cos * cxp - sin * cyp + (x1 + x2) / 2;
  const cy = sin * cxp + cos * cyp + (y1 + y2) / 2;
  const angle = (ux: number, uy: number, vx: number, vy: number): number => {
    const a = Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
    return a;
  };
  const theta = angle(1, 0, (xp - cxp) / rx, (yp - cyp) / ry);
  let delta = angle((xp - cxp) / rx, (yp - cyp) / ry, (-xp - cxp) / rx, (-yp - cyp) / ry);
  if (!sweep && delta > 0) delta -= 2 * Math.PI;
  if (sweep && delta < 0) delta += 2 * Math.PI;
  // arcToBeziers works on an axis-aligned ellipse about the origin; turn its points by the arc's rotation.
  return arcToBeziers(0, 0, rx, ry, theta, delta).map((s) => {
    if (s.op !== 'cubic') return s;
    const turn = (px: number, py: number): [number, number] => [cx + cos * px - sin * py, cy + sin * px + cos * py];
    const [ax, ay] = turn(s.x1, s.y1);
    const [bx, by] = turn(s.x2, s.y2);
    const [ex, ey] = turn(s.x, s.y);
    return { op: 'cubic', x1: ax, y1: ay, x2: bx, y2: by, x: ex, y: ey };
  });
}

/* ------------------------------------------------------------------ shapes */

const KAPPA = 0.5522847498307936;

function ellipsePath(cx: number, cy: number, rx: number, ry: number): Array<PathSegment> {
  const kx = rx * KAPPA;
  const ky = ry * KAPPA;
  return [
    { op: 'move', x: cx + rx, y: cy },
    { op: 'cubic', x1: cx + rx, y1: cy + ky, x2: cx + kx, y2: cy + ry, x: cx, y: cy + ry },
    { op: 'cubic', x1: cx - kx, y1: cy + ry, x2: cx - rx, y2: cy + ky, x: cx - rx, y: cy },
    { op: 'cubic', x1: cx - rx, y1: cy - ky, x2: cx - kx, y2: cy - ry, x: cx, y: cy - ry },
    { op: 'cubic', x1: cx + kx, y1: cy - ry, x2: cx + rx, y2: cy - ky, x: cx + rx, y: cy },
    { op: 'close' },
  ];
}

function rectPath(x: number, y: number, w: number, h: number, rxIn: number, ryIn: number): Array<PathSegment> {
  const rx = Math.min(rxIn, w / 2);
  const ry = Math.min(ryIn, h / 2);
  if (!(rx > 0) || !(ry > 0)) {
    return [
      { op: 'move', x, y },
      { op: 'line', x: x + w, y },
      { op: 'line', x: x + w, y: y + h },
      { op: 'line', x, y: y + h },
      { op: 'close' },
    ];
  }
  const kx = rx * (1 - KAPPA);
  const ky = ry * (1 - KAPPA);
  const r = x + w;
  const b = y + h;
  return [
    { op: 'move', x: x + rx, y },
    { op: 'line', x: r - rx, y },
    { op: 'cubic', x1: r - kx, y1: y, x2: r, y2: y + ky, x: r, y: y + ry },
    { op: 'line', x: r, y: b - ry },
    { op: 'cubic', x1: r, y1: b - ky, x2: r - kx, y2: b, x: r - rx, y: b },
    { op: 'line', x: x + rx, y: b },
    { op: 'cubic', x1: x + kx, y1: b, x2: x, y2: b - ky, x, y: b - ry },
    { op: 'line', x, y: y + ry },
    { op: 'cubic', x1: x, y1: y + ky, x2: x + kx, y2: y, x: x + rx, y },
    { op: 'close' },
  ];
}

function transformSegments(segments: ReadonlyArray<PathSegment>, m: Matrix): Array<PathSegment> {
  return segments.map((s) => {
    if (s.op === 'close') return s;
    if (s.op === 'cubic') {
      const [x1, y1] = apply(m, s.x1, s.y1);
      const [x2, y2] = apply(m, s.x2, s.y2);
      const [x, y] = apply(m, s.x, s.y);
      return { op: 'cubic', x1, y1, x2, y2, x, y };
    }
    const [x, y] = apply(m, s.x, s.y);
    return { op: s.op, x, y };
  });
}

/* ------------------------------------------------------------------ the reader */

interface Viewport {
  readonly width: number;
  readonly height: number;
}

interface Context {
  readonly prims: Array<PicturePrim>;
  readonly skipped: Set<string>;
  /** Gradient and pattern ids → the colour they are painted in here. */
  readonly paintServers: Map<string, Colour>;
}

/** The viewBox → viewport matrix of an `svg` element, by its `preserveAspectRatio`. */
function viewBoxMatrix(
  box: ReadonlyArray<number>,
  width: number,
  height: number,
  aspect: string | undefined,
): Matrix {
  const [vx, vy, vw, vh] = box as [number, number, number, number];
  if (!(vw > 0) || !(vh > 0)) return IDENTITY;
  let sx = width / vw;
  let sy = height / vh;
  const words = (aspect ?? 'xMidYMid meet').trim().split(/\s+/);
  const align = words[0] ?? 'xMidYMid';
  let tx = -vx * sx;
  let ty = -vy * sy;
  if (align !== 'none') {
    const s = words[1] === 'slice' ? Math.max(sx, sy) : Math.min(sx, sy);
    sx = sy = s;
    const freeX = width - vw * s;
    const freeY = height - vh * s;
    const ax = align.includes('xMid') ? 0.5 : align.includes('xMax') ? 1 : 0;
    const ay = align.includes('YMid') ? 0.5 : align.includes('YMax') ? 1 : 0;
    tx = -vx * s + freeX * ax;
    ty = -vy * s + freeY * ay;
  }
  return [sx, 0, 0, sy, tx, ty];
}

function paint(
  value: string,
  style: Style,
  opacity: number,
  context: Context,
): string | undefined {
  const current = parseColour(style.color, { hex: '000000', alpha: 1 }) ?? null;
  let colour: Colour | null | undefined;
  const url = /^url\(\s*['"]?#([^'")\s]+)['"]?\s*\)\s*(.*)$/i.exec(value.trim());
  if (url) {
    colour = context.paintServers.get(url[1]!);
    if (colour) context.skipped.add('gradient or pattern (painted in one colour)');
    else colour = url[2] ? parseColour(url[2], current) : null;
  } else {
    colour = parseColour(value, current);
  }
  if (!colour) return undefined;
  const alpha = colour.alpha * opacity;
  if (alpha <= 0.002) return undefined;
  return overPaper(colour.hex, alpha);
}

function dashOf(text: string, style: Viewport, fontSize: number, scale: number): Array<number> | undefined {
  if (!text || text === 'none') return undefined;
  const parts = text.split(/[\s,]+/).filter(Boolean).map((t) => length(t, Math.hypot(style.width, style.height) / Math.SQRT2, fontSize) * scale);
  if (!parts.length || parts.some((p) => !(p >= 0)) || parts.every((p) => p === 0)) return undefined;
  return parts.length % 2 === 1 ? [...parts, ...parts] : parts;
}

function emitPath(
  subpaths: ReadonlyArray<ReadonlyArray<PathSegment>>,
  style: Style,
  m: Matrix,
  viewport: Viewport,
  context: Context,
  closedFill = true,
): void {
  if (!style.visible || subpaths.length === 0) return;
  const fill = closedFill ? paint(style.fill, style, style.fillOpacity * style.opacity, context) : undefined;
  const strokeHex = paint(style.stroke, style, style.strokeOpacity * style.opacity, context);
  const scale = scaleOf(m);
  const width = length(style.strokeWidth, Math.hypot(viewport.width, viewport.height) / Math.SQRT2, style.fontSize, 1) * scale;
  const stroke: StrokeStyle | undefined =
    strokeHex !== undefined && width > 0
      ? {
          colorHex: strokeHex,
          widthPt: width,
          ...(style.cap === 'round' || style.cap === 'square' ? { cap: style.cap } : {}),
          ...(style.join === 'round' || style.join === 'bevel' ? { join: style.join } : {}),
          ...(() => {
            const dash = dashOf(style.dash, viewport, style.fontSize, scale);
            return dash ? { dash } : {};
          })(),
        }
      : undefined;
  if (fill === undefined && stroke === undefined) return;
  const paths: Array<VectorPath> = subpaths.map((segments) => ({
    segments: transformSegments(segments, m),
    ...(style.fillRule === 'evenodd' ? { fillRule: 'evenodd' as const } : {}),
  }));
  context.prims.push({ kind: 'path', paths, ...(fill !== undefined ? { fillColorHex: fill } : {}), ...(stroke ? { stroke } : {}) });
}

function pointsOf(text: string | undefined): Array<[number, number]> {
  const v = numbers(text);
  const out: Array<[number, number]> = [];
  for (let i = 0; i + 1 < v.length; i += 2) out.push([v[i]!, v[i + 1]!]);
  return out;
}

function firstLength(text: string | undefined, reference: number, fontSize: number): number | undefined {
  if (text === undefined) return undefined;
  const first = text.trim().split(/[\s,]+/)[0];
  return first === undefined || first === '' ? undefined : length(first, reference, fontSize);
}

const BASE64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function decodeBase64(text: string): Uint8Array {
  const clean = text.replace(/[^A-Za-z0-9+/]/g, '');
  const out = new Uint8Array(Math.floor((clean.length * 3) / 4));
  let bits = 0;
  let value = 0;
  let at = 0;
  for (const ch of clean) {
    value = (value << 6) | BASE64.indexOf(ch);
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      out[at++] = (value >> bits) & 0xff;
    }
  }
  return out.subarray(0, at);
}

/**
 * The text a `text` element draws, as lines: each `tspan` that sets an `x` starts a new one. A `tspan` that only
 * moves the pen (`dx`, `dy`) or changes the type carries on the line it is in, as a part of its own.
 */
function emitText(node: Node, style: Style, m: Matrix, viewport: Viewport, context: Context): void {
  interface Part {
    gap: number;
    /** The part's baseline, in the element's own units. */
    y: number;
    text: string;
    style: Style;
  }
  interface Line {
    x: number;
    parts: Array<Part>;
  }
  const lines: Array<Line> = [];
  let y = 0;
  let gap = 0;
  let moved = false;
  const place = (attrs: Record<string, string>, s: Style, first: boolean): void => {
    const ax = firstLength(attrs.x, viewport.width, s.fontSize);
    const ay = firstLength(attrs.y, viewport.height, s.fontSize);
    const dx = firstLength(attrs.dx, viewport.width, s.fontSize) ?? 0;
    const dy = firstLength(attrs.dy, viewport.height, s.fontSize) ?? 0;
    if (ay !== undefined) y = ay;
    y += dy;
    if (first || ax !== undefined) {
      lines.push({ x: (ax ?? 0) + dx, parts: [] });
      gap = 0;
    } else {
      gap += dx;
    }
    if (dx !== 0 || dy !== 0 || ay !== undefined) moved = true;
  };
  const walk = (n: Node, s: Style, first: boolean): void => {
    const attrs = attrsOf(n);
    const own = inherit(s, declarations(attrs));
    place(attrs, own, first);
    for (const child of childrenOf(n)) {
      const tag = tagOf(child);
      if (tag === undefined) {
        const text = textOf(child).replace(/\s+/g, ' ');
        if (text === '') continue;
        const { parts } = lines[lines.length - 1]!;
        const last = parts[parts.length - 1];
        if (last && !moved && sameType(last.style, own)) last.text += text;
        else parts.push({ gap, y, text, style: own });
        gap = 0;
        moved = false;
      } else if (localName(tag) === 'tspan') {
        walk(child, own, false);
      }
    }
  };
  walk(node, style, true);
  const scale = scaleOf(m);
  const angle = Math.atan2(m[1], m[0]);
  for (const line of lines) {
    // White space at either end of a line is not drawn; between its parts it is.
    const parts = line.parts;
    if (parts[0]) parts[0].text = parts[0].text.trimStart();
    const end = parts[parts.length - 1];
    if (end) end.text = end.text.trimEnd();
    const drawn = parts.flatMap((part) => {
      const s = part.style;
      if (!part.text || !s.visible || s.fontSize <= 0) return [];
      const colour = paint(s.fill, s, s.fillOpacity * s.opacity, context);
      return colour === undefined ? [] : [{ ...part, colour }];
    });
    const [head, ...rest] = drawn;
    if (!head) continue;
    const s = head.style;
    // The primitive takes the baseline or the top; SVG's other baselines are shifted to the alphabetic one.
    const b = s.baseline;
    const shift =
      b === 'middle' || b === 'central'
        ? 0.35 * s.fontSize
        : b === 'hanging' || b === 'text-before-edge' || b === 'text-top'
          ? 0.8 * s.fontSize
          : b === 'text-after-edge' || b === 'ideographic' || b === 'text-bottom'
            ? -0.2 * s.fontSize
            : 0;
    const [px, py] = apply(m, line.x, head.y + shift);
    const family = s.fontFamily.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '');
    context.prims.push({
      kind: 'text',
      text: head.text,
      x: px,
      y: py,
      alignH: s.anchor === 'middle' ? 'center' : s.anchor === 'end' ? 'right' : 'left',
      alignBaseline: true,
      sizeLu: s.fontSize * scale,
      colorHex: head.colour,
      ...(family ? { fontFamily: family } : {}),
      ...faceOf(s),
      // The picture's y runs down, so a clockwise turn on the page is a positive angle here.
      ...(Math.abs(angle) > 1e-6 ? { escapement: Math.round((-angle * 1800) / Math.PI) } : {}),
      ...(rest.length > 0
        ? {
            rest: rest.map((part) => ({
              text: part.text,
              gapLu: part.gap * scale,
              dropLu: (part.y - head.y) * scale,
              sizeLu: part.style.fontSize * scale,
              colorHex: part.colour,
              ...faceOf(part.style),
            })),
          }
        : {}),
    });
  }
}

function faceOf(s: Style): { bold?: true; italic?: true } {
  return {
    ...(s.fontWeight === 'bold' || Number.parseInt(s.fontWeight, 10) >= 600 ? { bold: true as const } : {}),
    ...(s.fontStyle === 'italic' || s.fontStyle === 'oblique' ? { italic: true as const } : {}),
  };
}

/** Whether two stretches of text are drawn alike, so the second needs no part of its own. */
function sameType(a: Style, b: Style): boolean {
  return (
    a.fontSize === b.fontSize &&
    a.fontWeight === b.fontWeight &&
    a.fontStyle === b.fontStyle &&
    a.fill === b.fill &&
    a.fillOpacity === b.fillOpacity &&
    a.opacity === b.opacity &&
    a.visible === b.visible
  );
}

const SKIP_SILENTLY = new Set(['title', 'desc', 'metadata', 'defs', 'style', 'script', 'symbol', 'marker']);

function collectPaintServers(node: Node, context: Context): void {
  const tag = tagOf(node);
  if (tag === undefined) return;
  const name = localName(tag);
  if (name === 'linearGradient' || name === 'radialGradient' || name === 'pattern') {
    const id = attrsOf(node).id;
    const stop = childrenOf(node).find((c) => {
      const t = tagOf(c);
      return t !== undefined && localName(t) === 'stop';
    });
    if (id && stop) {
      const d = declarations(attrsOf(stop));
      const colour = parseColour(d['stop-color'] ?? 'black', null);
      if (colour) context.paintServers.set(id, { hex: colour.hex, alpha: colour.alpha * opacityOf(d['stop-opacity'], 1) });
    }
  }
  for (const child of childrenOf(node)) collectPaintServers(child, context);
}

function walkElement(node: Node, parent: Style, m0: Matrix, viewport: Viewport, context: Context): void {
  const tag = tagOf(node);
  if (tag === undefined) return;
  const name = localName(tag);
  if (SKIP_SILENTLY.has(name) || name === 'linearGradient' || name === 'radialGradient' || name === 'pattern') return;
  const attrs = attrsOf(node);
  const d = declarations(attrs);
  if (d.display === 'none') return;
  const style = inherit(parent, d);
  const m = d.transform ? multiply(m0, parseTransform(d.transform)) : m0;
  if (d['clip-path'] && d['clip-path'] !== 'none') context.skipped.add('clip-path');
  if (d.mask && d.mask !== 'none') context.skipped.add('mask');
  if (d.filter && d.filter !== 'none') context.skipped.add('filter');
  const fs = style.fontSize;
  const len = (key: string, ref: number): number => length(d[key], ref, fs);
  switch (name) {
    case 'svg': {
      // A nested viewport: its x, y and size place it; its viewBox maps into it. Its content is not clipped.
      const width = d.width !== undefined ? len('width', viewport.width) : viewport.width;
      const height = d.height !== undefined ? len('height', viewport.height) : viewport.height;
      const box = numbers(d.viewBox ?? d.viewbox);
      const placed = multiply(m, [1, 0, 0, 1, len('x', viewport.width), len('y', viewport.height)]);
      const inner = box.length === 4 ? multiply(placed, viewBoxMatrix(box, width, height, d.preserveAspectRatio)) : placed;
      const innerViewport = box.length === 4 ? { width: box[2]!, height: box[3]! } : { width, height };
      for (const child of childrenOf(node)) walkElement(child, style, inner, innerViewport, context);
      return;
    }
    case 'g':
    case 'a':
      for (const child of childrenOf(node)) walkElement(child, style, m, viewport, context);
      return;
    case 'switch': {
      const first = childrenOf(node).find((c) => tagOf(c) !== undefined);
      if (first) walkElement(first, style, m, viewport, context);
      return;
    }
    case 'path':
      if (d.d) emitPath(parsePathData(d.d), style, m, viewport, context);
      return;
    case 'rect': {
      const w = len('width', viewport.width);
      const h = len('height', viewport.height);
      if (!(w > 0) || !(h > 0)) return;
      const rxText = d.rx !== undefined && d.rx !== 'auto' ? d.rx : undefined;
      const ryText = d.ry !== undefined && d.ry !== 'auto' ? d.ry : undefined;
      const rx = rxText !== undefined ? length(rxText, viewport.width, fs) : ryText !== undefined ? length(ryText, viewport.height, fs) : 0;
      const ry = ryText !== undefined ? length(ryText, viewport.height, fs) : rx;
      emitPath([rectPath(len('x', viewport.width), len('y', viewport.height), w, h, rx, ry)], style, m, viewport, context);
      return;
    }
    case 'circle': {
      const r = length(d.r, Math.hypot(viewport.width, viewport.height) / Math.SQRT2, fs);
      if (r > 0) emitPath([ellipsePath(len('cx', viewport.width), len('cy', viewport.height), r, r)], style, m, viewport, context);
      return;
    }
    case 'ellipse': {
      const rx = len('rx', viewport.width);
      const ry = len('ry', viewport.height);
      if (rx > 0 && ry > 0) emitPath([ellipsePath(len('cx', viewport.width), len('cy', viewport.height), rx, ry)], style, m, viewport, context);
      return;
    }
    case 'line':
      emitPath(
        [[
          { op: 'move', x: len('x1', viewport.width), y: len('y1', viewport.height) },
          { op: 'line', x: len('x2', viewport.width), y: len('y2', viewport.height) },
        ]],
        style,
        m,
        viewport,
        context,
        false,
      );
      return;
    case 'polyline':
    case 'polygon': {
      const pts = pointsOf(d.points);
      if (pts.length < 2) return;
      const segments: Array<PathSegment> = pts.map(([x, y], i) => ({ op: i === 0 ? 'move' : 'line', x, y }));
      if (name === 'polygon') segments.push({ op: 'close' });
      emitPath([segments], style, m, viewport, context);
      return;
    }
    case 'text':
      emitText(node, style, m, viewport, context);
      return;
    case 'image': {
      const href = d.href ?? '';
      const data = /^data:image\/png;base64,(.*)$/is.exec(href.trim());
      const w = len('width', viewport.width);
      const h = len('height', viewport.height);
      if (!data || !(w > 0) || !(h > 0)) {
        context.skipped.add(data ? 'image without a size' : 'image that is not an embedded PNG');
        return;
      }
      if (Math.abs(m[1]) > 1e-9 || Math.abs(m[2]) > 1e-9) context.skipped.add('turned image (drawn upright)');
      const [x0, y0] = apply(m, len('x', viewport.width), len('y', viewport.height));
      context.prims.push({ kind: 'image', x: x0, y: y0, width: w * Math.abs(m[0]), height: h * Math.abs(m[3]), png: decodeBase64(data[1]!) });
      return;
    }
    default:
      context.skipped.add(name);
  }
}

/**
 * Read an SVG file into a {@link MetaPicture}: its primitives in the root viewBox's units, y down. Throws when the
 * bytes are not an SVG document.
 */
export function readSvg(bytes: Uint8Array): MetaPicture {
  let text = decoder.decode(bytes);
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const tree = parser.parse(text) as Array<Node>;
  const root = tree.find((n) => {
    const tag = tagOf(n);
    return tag !== undefined && localName(tag) === 'svg';
  });
  if (!root) throw new Error('not an SVG document');
  const d = declarations(attrsOf(root));
  const box = numbers(d.viewBox ?? d.viewbox);
  const hasBox = box.length === 4 && box[2]! > 0 && box[3]! > 0;
  // Without a viewBox the picture's box is its own size in user units (300 × 150, CSS's default replaced size).
  const width = hasBox ? box[2]! : length(d.width, 300, 16, 300) || 300;
  const height = hasBox ? box[3]! : length(d.height, 150, 16, 150) || 150;
  const context: Context = { prims: [], skipped: new Set(), paintServers: new Map() };
  collectPaintServers(root, context);
  const style = inherit(ROOT_STYLE, d);
  const m = d.transform ? parseTransform(d.transform) : IDENTITY;
  const viewport = { width, height };
  for (const child of childrenOf(root)) walkElement(child, style, m, viewport, context);
  return {
    left: hasBox ? box[0]! : 0,
    top: hasBox ? box[1]! : 0,
    width,
    height,
    prims: context.prims,
    skipped: [...context.skipped],
  };
}
