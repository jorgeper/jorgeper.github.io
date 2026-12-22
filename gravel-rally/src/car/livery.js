// Paints the bodywork: colours, stripes, numbers, windows, shut lines and lamps, all in metres on the car.
// Two canvases come out: colour, and a mask (red = glass, green = finish, blue = panel gap depth).
const PPM = 640, SIZE = 4096;
const Z = 2.2, Y1 = 1.5, HX = 0.88;
export const ATLAS = { PPM, SIZE, Z, Y1, HX, rowR: 928, rowT: 1856, rowE: 2982, endW: 1126 };
// finish codes in the green channel
const PAINT = 0, SATIN = 90, PLASTIC = 130, TAIL = 180, AMBER = 210, CHROME = 255;

export function paintLivery(spec) {
  const mk = () => { const c = document.createElement('canvas'); c.width = c.height = SIZE; return c.getContext('2d', { willReadFrequently: false }); };
  const C = mk(), M = mk(), M_ = (g, b = 0, r = 0) => `rgb(${r},${g},${b})`;
  const views = {
    L: { x: 0, y: 0, w: 2816, h: 928, t: [-PPM, 0, 0, -PPM, Z * PPM, Y1 * PPM], sx: -1, sy: -1 },          // (z, y) seen from the left
    R: { x: 0, y: 928, w: 2816, h: 928, t: [PPM, 0, 0, -PPM, Z * PPM, Y1 * PPM], sx: 1, sy: -1 },
    T: { x: 0, y: 1856, w: 2816, h: 1126, t: [-PPM, 0, 0, PPM, Z * PPM, HX * PPM], sx: -1, sy: 1 },         // (z, x)
    F: { x: 0, y: 2982, w: 1126, h: 928, t: [PPM, 0, 0, -PPM, HX * PPM, Y1 * PPM], sx: 1, sy: -1 },         // (x, y)
    B: { x: 1126, y: 2982, w: 1126, h: 928, t: [-PPM, 0, 0, -PPM, HX * PPM, Y1 * PPM], sx: -1, sy: -1 },
  };
  /** Draw on one or more views; fn receives a context already scaled to metres. */
  const on = (names, fn, g = C) => {
    for (const n of names) {
      const v = views[n]; g.save(); g.beginPath(); g.rect(v.x, v.y, v.w, v.h); g.clip();
      g.translate(v.x, v.y); g.transform(...v.t); g.lineJoin = 'round'; g.lineCap = 'round'; fn(g, v, n); g.restore();
    }
  };
  const both = (names, fn, color, mask) => { on(names, (g, v, n) => { g.fillStyle = g.strokeStyle = color; fn(g, v, n); }, C); on(names, (g, v, n) => { g.fillStyle = g.strokeStyle = mask; fn(g, v, n); }, M); };
  const poly = (g, pts, r = 0) => {
    g.beginPath(); const n = pts.length;
    if (!r) pts.forEach((p, i) => (i ? g.lineTo(...p) : g.moveTo(...p)));
    else for (let i = 0; i < n; i++) { const a = pts[(i + n - 1) % n], b = pts[i], c = pts[(i + 1) % n], la = Math.hypot(a[0] - b[0], a[1] - b[1]), lc = Math.hypot(c[0] - b[0], c[1] - b[1]), q = Math.min(r, la / 2, lc / 2); const p1 = [b[0] + ((a[0] - b[0]) / la) * q, b[1] + ((a[1] - b[1]) / la) * q], p2 = [b[0] + ((c[0] - b[0]) / lc) * q, b[1] + ((c[1] - b[1]) / lc) * q]; if (i) g.lineTo(...p1); else g.moveTo(...p1); g.quadraticCurveTo(...b, ...p2); }
    g.closePath();
  };
  const text = (names, str, x, y, size, color, o = {}) => on(names, (g, v) => { g.save(); g.translate(x, y); g.scale(v.sx, v.sy); if (o.rot) g.rotate(o.rot); g.scale(0.01, 0.01); g.fillStyle = color; g.font = `${o.style || ''} ${o.weight || 900} ${size * 100}px ${o.font || '"Arial Black", "Helvetica Neue", Arial, sans-serif'}`; g.textAlign = o.align || 'center'; g.textBaseline = 'middle'; if (o.squash) g.scale(o.squash, 1); g.fillText(str, 0, 0); g.restore(); });
  const gap = (names, pts, w = 0.007, close = false) => {
    const d = (g) => { g.beginPath(); pts.forEach((p, i) => (i ? g.lineTo(...p) : g.moveTo(...p))); if (close) g.closePath(); g.lineWidth = w; g.stroke(); };
    on(names, (g) => { g.strokeStyle = 'rgba(8,8,9,.92)'; d(g); }, C);
    on(names, (g) => { g.globalCompositeOperation = 'lighten'; g.strokeStyle = 'rgb(0,0,255)'; g.lineWidth = w; d(g); }, M);
  };
  const glass = (names, pts, r = 0.035, rub = 0.03) => {
    both(names, (g) => { poly(g, pts, r); g.lineWidth = rub * 2; g.stroke(); g.fill(); }, '#0b0b0c', M_(PLASTIC));
    on(names, (g) => { g.fillStyle = M_(PLASTIC, 0, 255); poly(g, pts, r); g.fill(); }, M);
  };
  const all = ['L', 'R', 'T', 'F', 'B'];
  M.fillStyle = M_(PAINT); M.fillRect(0, 0, SIZE, SIZE);
  (spec.id === 'mk2' ? mk2 : wrc)({ C, M, on, both, poly, text, gap, glass, all, M_ });
  return { color: C.canvas, mask: M.canvas };
}

function mk2({ C, on, both, poly, text, gap, glass, all, M_ }) {
  const WHITE = '#e9e6de', NAVY = '#14284f', SKY = '#3b93cf', RED = '#cf2a2a', INK = '#121214';
  C.fillStyle = WHITE; C.fillRect(0, 0, SIZE, SIZE);
  // Three-colour sweep from the front wheel up over the tail.
  const sweep = (off, w, col) => on(['L', 'R'], (g) => { g.strokeStyle = col; g.lineWidth = w; g.lineCap = 'butt'; g.beginPath(); g.moveTo(2.3, 0.38 + off); g.lineTo(0.75, 0.43 + off); g.bezierCurveTo(-0.15, 0.47 + off, -0.75, 0.62 + off, -1.25, 0.86 + off); g.lineTo(-2.3, 1.36 + off); g.stroke(); });
  sweep(0.0, 0.115, NAVY); sweep(0.115, 0.082, SKY); sweep(0.205, 0.062, RED);
  on(['L', 'R'], (g) => { g.fillStyle = NAVY; g.beginPath(); g.moveTo(2.3, 0.1); g.lineTo(2.3, 0.34); g.lineTo(0.75, 0.38); g.bezierCurveTo(-0.15, 0.42, -0.75, 0.57, -1.25, 0.81); g.lineTo(-2.3, 1.31); g.lineTo(-2.3, 0.1); g.closePath(); g.fill(); });
  on(['B'], (g) => { g.fillStyle = NAVY; g.fillRect(-1, 0, 2, 2); });
  // Roof and bonnet stripes carry the same three colours.
  on(['T'], (g) => { for (const s of [1, -1]) { g.fillStyle = NAVY; g.fillRect(-2.2, s * 0.30 - 0.045, 4.4, 0.09); g.fillStyle = SKY; g.fillRect(-2.2, s * 0.385 - 0.028, 4.4, 0.056); g.fillStyle = RED; g.fillRect(-2.2, s * 0.44 - 0.016, 4.4, 0.032); } });
  // Matt black bonnet, to keep the low sun out of the driver's eyes.
  both(['T'], (g) => { poly(g, [[1.80, -0.585], [1.80, 0.585], [0.80, 0.60], [0.80, -0.60]], 0.05); g.fill(); }, '#19191b', M_(90));
  on(['T'], (g) => { g.fillStyle = NAVY; g.fillRect(-2.2, -0.9, 0.62, 1.8); });
  // Windows
  both(['L', 'R'], (g) => { g.lineWidth = 0.018; g.beginPath(); g.moveTo(0.60, 0.925); g.lineTo(-1.28, 0.945); g.stroke(); }, INK, M_(130));
  glass(['L', 'R'], [[0.500, 0.985], [0.030, 1.305], [-0.525, 1.318], [-0.535, 0.985]], 0.03, 0.022);
  glass(['L', 'R'], [[-0.625, 0.985], [-0.625, 1.316], [-0.90, 1.300], [-1.045, 1.18], [-1.17, 1.02], [-1.13, 0.985]], 0.03, 0.022);
  glass(['T'], [[0.665, -0.40], [0.685, 0], [0.665, 0.40], [0.60, 0.60], [0.085, 0.485], [0.125, 0], [0.085, -0.485], [0.60, -0.60]], 0.05, 0.026);
  glass(['T'], [[-1.485, -0.54], [-1.525, 0], [-1.485, 0.54], [-1.10, 0.455], [-1.085, 0], [-1.10, -0.455]], 0.05, 0.026);
  // Sun strip
  on(['T'], (g) => { g.fillStyle = NAVY; poly(g, [[0.20, -0.52], [0.24, 0], [0.20, 0.52], [0.085, 0.485], [0.125, 0], [0.085, -0.485]], 0.02); g.fill(); });
  on(['T'], (g) => { g.fillStyle = 'rgb(0,0,0)'; g.globalCompositeOperation = 'darken'; g.fillStyle = 'rgb(0,255,255)'; poly(g, [[0.20, -0.52], [0.24, 0], [0.20, 0.52], [0.085, 0.485], [0.125, 0], [0.085, -0.485]], 0.02); g.fill(); }, arguments[0].M);
  // Doors, wings, boot
  gap(['B'], [[-0.60, 0.95], [-0.60, 0.64], [0.60, 0.64], [0.60, 0.95]], 0.007);
  // Sills, chin spoiler, arch lips
  both(['L', 'R'], (g) => { g.fillRect(-0.92, 0.1, 1.84, 0.185); }, INK, M_(130));
  on(['F'], (g) => { g.fillStyle = NAVY; g.fillRect(-0.95, 0.0, 1.9, 0.485); });
  both(['F'], (g) => { g.fillRect(-0.9, 0.0, 1.8, 0.375); }, INK, M_(130));
  both(['L', 'R'], (g) => { g.fillRect(1.70, 0.0, 0.6, 0.375); }, INK, M_(130));
  both(['B'], (g) => { g.fillRect(-0.9, 0.0, 1.8, 0.40); }, INK, M_(130));
  // Nose: black mask between the lamps
  both(['F'], (g) => { poly(g, [[-0.685, 0.505], [-0.69, 0.665], [-0.60, 0.692], [0.60, 0.692], [0.69, 0.665], [0.685, 0.505]], 0.05); g.fill(); }, '#0c0c0e', M_(130));
  on(['F'], (g) => { g.strokeStyle = '#27272a'; g.lineWidth = 0.006; for (let y = 0.52; y < 0.68; y += 0.02) { g.beginPath(); g.moveTo(-0.31, y); g.lineTo(0.31, y); g.stroke(); } });
  both(['F'], (g) => { for (const s of [1, -1]) { g.fillRect(s * 0.57 - 0.085, 0.415, 0.17, 0.05); } }, '#d9761a', M_(210));
  both(['F'], (g) => { g.lineWidth = 0.05; g.beginPath(); g.moveTo(-0.7, 0.44); g.lineTo(-0.7, 0.44); g.stroke(); }, INK, M_(130));
  // Tail
  both(['B'], (g) => { poly(g, [[-0.70, 0.655], [-0.70, 0.835], [0.70, 0.835], [0.70, 0.655]], 0.02); g.fill(); }, '#101012', M_(130));
  for (const s of [1, -1]) {
    both(['B'], (g) => { g.fillRect(s > 0 ? 0.42 : -0.60, 0.675, 0.18, 0.14); }, '#7c0c10', M_(180));
    both(['B'], (g) => { g.fillRect(s > 0 ? 0.605 : -0.69, 0.675, 0.085, 0.14); }, '#b8560e', M_(210));
    both(['B'], (g) => { g.fillRect(s > 0 ? 0.35 : -0.415, 0.675, 0.065, 0.14); }, '#c9c9c4', M_(255));
  }
  both([s2('L'), s2('R')], (g) => { g.fillRect(-2.2, 0.675, 0.22, 0.14); }, '#b8560e', M_(210));
  both(['B'], (g) => { g.fillRect(-0.265, 0.69, 0.53, 0.115); }, '#e8c21c', M_(130));
  text(['B'], 'RSV 200G', 0, 0.747, 0.095, '#111', { weight: 700, font: 'Arial Narrow, Arial, sans-serif' });
  // Door plates
  both(['L', 'R'], (g) => { poly(g, [[0.36, 0.44], [0.36, 0.86], [-0.33, 0.86], [-0.33, 0.44]], 0.03); g.fill(); }, '#f4f2ec', M_(0));
  on(['L', 'R'], (g) => { g.strokeStyle = INK; g.lineWidth = 0.012; poly(g, [[0.345, 0.455], [0.345, 0.845], [-0.315, 0.845], [-0.315, 0.455]], 0.025); g.stroke(); g.fillStyle = INK; g.fillRect(-0.315, 0.755, 0.66, 0.09); });
  text(['L', 'R'], 'GRAVEL RALLY', 0.015, 0.798, 0.062, '#f4f2ec', { weight: 800 });
  text(['L', 'R'], '7', 0.015, 0.595, 0.30, INK);
  both(['T'], (g) => { poly(g, [[-0.05, -0.29], [-0.05, 0.29], [-0.72, 0.29], [-0.72, -0.29]], 0.04); g.fill(); }, '#f4f2ec', M_(0));
  on(['T'], (g) => { g.save(); g.translate(-0.385, 0); g.rotate(Math.PI / 2); g.scale(-0.01, 0.01); g.scale(-1, 1); g.fillStyle = INK; g.font = '900 52px "Arial Black", Arial'; g.textAlign = 'center'; g.textBaseline = 'middle'; g.scale(1, -1); g.scale(1, -1); g.fillText('7', 0, 2); g.restore(); });
  // Trade names (all invented)
  text(['L', 'R'], 'NORTHLINE', -1.875, 0.60, 0.044, '#f4f2ec', { style: 'italic', rot: 0 });
  text(['L', 'R'], 'HALDEN LAMPS', 0.04, 0.375, 0.042, '#e9e6de', { weight: 800 });
  both(['L', 'R'], (g) => { g.beginPath(); g.arc(-1.42, 0.872, 0.052, 0, 7); g.fill(); }, '#1b1b1d', M_(130));
  text(['B'], 'NORTHLINE', 0, 0.885, 0.07, '#f4f2ec', { style: 'italic' });
  function s2(n) { return n; }
}

function wrc({ C, on, both, poly, text, gap, glass, M_ }) {
  const BLUE = '#0b2a63', WHITE = '#eceae4', FIRE = '#ff5a14', INK = '#101114';
  C.fillStyle = BLUE; C.fillRect(0, 0, SIZE, SIZE);
  on(['L', 'R'], (g) => { g.fillStyle = WHITE; g.beginPath(); g.moveTo(-2.3, 0.52); g.lineTo(-0.7, 0.40); g.lineTo(0.75, 0.34); g.lineTo(2.3, 0.30); g.lineTo(2.3, 0.05); g.lineTo(-2.3, 0.05); g.fill(); g.strokeStyle = FIRE; g.lineWidth = 0.055; g.beginPath(); g.moveTo(-2.3, 0.565); g.lineTo(-0.7, 0.445); g.lineTo(0.75, 0.385); g.lineTo(2.3, 0.345); g.stroke();
    g.fillStyle = WHITE; g.beginPath(); g.moveTo(-0.95, 1.0); g.lineTo(-1.45, 0.60); g.lineTo(-2.3, 0.70); g.lineTo(-2.3, 1.6); g.lineTo(-1.5, 1.6); g.fill(); g.strokeStyle = FIRE; g.lineWidth = 0.05; g.beginPath(); g.moveTo(-0.93, 1.03); g.lineTo(-1.42, 0.625); g.stroke(); });
  on(['F'], (g) => { g.fillStyle = WHITE; g.fillRect(-1, 0, 2, 0.33); g.fillStyle = FIRE; g.fillRect(-1, 0.33, 2, 0.045); });
  on(['B'], (g) => { g.fillStyle = WHITE; g.fillRect(-1, 0.62, 2, 1); g.fillStyle = FIRE; g.fillRect(-1, 0.585, 2, 0.045); });
  on(['T'], (g) => { g.fillStyle = WHITE; g.beginPath(); g.moveTo(2.3, -0.26); g.lineTo(0.9, -0.42); g.lineTo(0.9, 0.42); g.lineTo(2.3, 0.26); g.fill(); g.strokeStyle = FIRE; g.lineWidth = 0.05; for (const s of [1, -1]) { g.beginPath(); g.moveTo(2.3, s * 0.285); g.lineTo(0.9, s * 0.445); g.stroke(); } g.fillStyle = WHITE; g.fillRect(-2.3, -1, 0.62, 2); });
  glass(['L', 'R'], [[0.605, 1.01], [-0.075, 1.340], [-0.44, 1.358], [-0.46, 1.005]], 0.03, 0.02);
  glass(['L', 'R'], [[-0.54, 1.005], [-0.54, 1.362], [-1.02, 1.345], [-1.15, 1.02]], 0.03, 0.02);
  glass(['L', 'R'], [[-1.24, 1.04], [-1.13, 1.325], [-1.40, 1.28], [-1.50, 1.08]], 0.03, 0.02);
  glass(['T'], [[0.86, -0.40], [0.895, 0], [0.86, 0.40], [0.78, 0.63], [0.0, 0.52], [0.055, 0], [0.0, -0.52], [0.78, -0.63]], 0.05, 0.03);
  glass(['B'], [[-0.55, 1.02], [-0.47, 1.30], [0.47, 1.30], [0.55, 1.02]], 0.05, 0.03);
  on(['T'], (g) => { g.fillStyle = BLUE; poly(g, [[0.15, -0.55], [0.19, 0], [0.15, 0.55], [0.0, 0.52], [0.055, 0], [0.0, -0.52]], 0.02); g.fill(); });
  on(['T'], (g) => { g.globalCompositeOperation = 'darken'; g.fillStyle = 'rgb(0,255,255)'; poly(g, [[0.15, -0.55], [0.19, 0], [0.15, 0.55], [0.0, 0.52], [0.055, 0], [0.0, -0.52]], 0.02); g.fill(); }, arguments[0].M);
  gap(['B'], [[-0.62, 1.33], [-0.66, 0.95], [-0.60, 0.60], [0.60, 0.60], [0.66, 0.95], [0.62, 1.33]], 0.007);
  // Bonnet vents, grille mouths
  both(['T'], (g) => { for (const s of [1, -1]) g.fillRect(1.31, s * 0.24 - 0.12, 0.22, 0.24); }, '#0a0a0b', M_(130));
  both(['F'], (g) => { poly(g, [[-0.41, 0.20], [-0.41, 0.425], [0.41, 0.425], [0.41, 0.20]], 0.03); g.fill(); poly(g, [[-0.37, 0.56], [-0.37, 0.64], [0.37, 0.64], [0.37, 0.56]], 0.02); g.fill(); for (const s of [1, -1]) { poly(g, [[s * 0.51, 0.22], [s * 0.51, 0.38], [s * 0.74, 0.38], [s * 0.74, 0.22]], 0.02); g.fill(); } }, '#0a0a0b', M_(130));
  // Triangular headlamps wrap into the wings
  both(['F'], (g) => { g.lineWidth = 0.022; for (const s of [1, -1]) { poly(g, [[s * 0.425, 0.652], [s * 0.44, 0.550], [s * 0.70, 0.565], [s * 0.765, 0.70], [s * 0.62, 0.732]], 0.022); g.stroke(); } }, '#0c0c0e', M_(130));
  for (const s of [1, -1]) both(['F'], (g) => { poly(g, [[s * 0.42, 0.655], [s * 0.44, 0.545], [s * 0.70, 0.565], [s * 0.76, 0.70], [s * 0.62, 0.735]], 0.02); g.fill(); }, '#cfd3d6', M_(255));
  both(['L', 'R'], (g) => { poly(g, [[2.15, 0.555], [1.86, 0.60], [1.66, 0.735], [1.75, 0.76], [2.1, 0.70]], 0.02); g.fill(); }, '#cfd3d6', M_(255));
  for (const s of [1, -1]) both(['B'], (g) => { poly(g, [[s * 0.60, 0.98], [s * 0.66, 1.36], [s * 0.76, 1.30], [s * 0.80, 0.90], [s * 0.70, 0.86]], 0.02); g.fill(); }, '#820d12', M_(180));
  both(['L', 'R'], (g) => { poly(g, [[-1.90, 0.88], [-1.81, 1.00], [-1.755, 1.30], [-1.80, 1.36], [-2.2, 1.36], [-2.2, 0.86]], 0.02); g.fill(); }, '#820d12', M_(180));
  both(['B'], (g) => { g.fillRect(-0.265, 0.66, 0.53, 0.115); }, '#f1efe9', M_(130));
  text(['B'], 'GR 01 RSW', 0, 0.717, 0.095, '#111', { weight: 700, font: 'Arial Narrow, Arial, sans-serif' });
  both(['L', 'R'], (g) => { g.fillRect(-0.95, 0.05, 1.9, 0.18); }, INK, M_(130));
  both(['L', 'R'], (g) => { poly(g, [[0.60, 0.50], [0.60, 0.92], [-0.09, 0.92], [-0.09, 0.50]], 0.03); g.fill(); }, '#f4f2ec', M_(0));
  on(['L', 'R'], (g) => { g.fillStyle = FIRE; g.fillRect(-0.075, 0.815, 0.66, 0.09); });
  text(['L', 'R'], 'GRAVEL RALLY', 0.255, 0.858, 0.062, '#f4f2ec', { weight: 800 }); text(['L', 'R'], '4', 0.255, 0.655, 0.30, INK);
  text(['L', 'R'], 'NORTHLINE', -1.60, 0.975, 0.058, BLUE, { style: 'italic' });
  text(['L', 'R'], 'TARN', -0.60, 0.72, 0.075, WHITE, { style: 'italic' });
  text(['B'], 'NORTHLINE', 0, 0.865, 0.11, BLUE, { style: 'italic' });
}
