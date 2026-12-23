// The two cars. Geometry is in metres, +X left, +Y up, +Z forward, origin at the centre of gravity.
const DEG = Math.PI / 180;

export const CARS = {
  mk2: {
    id: 'mk2',
    name: 'RS 2000', hp: 250,
    sub: '1976 · Group 4 · rear-wheel drive',
    mass: 1080,
    inertia: [1420, 1560, 410], // pitch, yaw, roll
    cgHeight: 0.47,
    front: { z: 1.13, track: 1.43, k: 27000, bump: 2700, rebound: 3500, arb: 9000, brake: 1500 },
    rear: { z: -1.28, track: 1.43, k: 24000, bump: 2400, rebound: 3200, arb: 3500, brake: 900 },
    wheelR: 0.312,
    travel: 0.24,
    wheelInertia: 1.15,
    maxSteer: 38 * DEG,
    grip: 1.0,
    frontGrip: 0.97,
    rearGrip: 1.07,
    help: { drift: 0.36, k: 22000, d: 6000, tc: 0.72, grip: 0.14, berm: 3.0, wide: 1.15, top: 46 },   // slide control: see physics.js. wide, top: how much bigger power slides get, and the speed (m/s) they pull up to
    drive: [0, 1],            // front / rear torque share
    lsd: { preload: 70, lock: 0.5 },
    cda: 0.92, down: 0.35,
    engine: {
      cyl: 4, idle: 1250, redline: 8900, limit: 9200, inertia: 0.085,
      torque: [[0, 80], [1000, 118], [2000, 150], [3000, 188], [4000, 218], [5000, 242], [6000, 262], [7000, 268], [8000, 252], [8800, 226], [9400, 150]],
      turbo: 0,
    },
    gears: [-2.9, 0, 2.62, 1.88, 1.42, 1.15, 0.95],
    final: 5.1,
    shiftTime: 0.13, shiftUp: 8500, shiftDown: 5900,
    box: { hx: 0.8, y0: -0.26, y1: 0.42, y2: 0.92, zf: 1.98, zr: -2.02, roofF: 0.35, roofR: -0.95, roofX: 0.56 },
  },
  wrc: {
    id: 'wrc',
    name: 'RS WRC', hp: 300,
    sub: '2001 · World Rally Car · four-wheel drive',
    mass: 1230,
    inertia: [1650, 1820, 480],
    cgHeight: 0.44,
    front: { z: 1.26, track: 1.55, k: 33000, bump: 3300, rebound: 4300, arb: 9000, brake: 1700 },
    rear: { z: -1.36, track: 1.55, k: 31000, bump: 3100, rebound: 4100, arb: 9000, brake: 1150 },
    wheelR: 0.325,
    travel: 0.26,
    wheelInertia: 1.3,
    maxSteer: 36 * DEG,
    grip: 1.06,
    frontGrip: 0.99,
    rearGrip: 1.02,
    help: { drift: 0.25, k: 24000, d: 7000, tc: 0.6, grip: 0.22, berm: 4.4, wide: 2.0, top: 53 },
    drive: [0.42, 0.58],
    lsd: { preload: 90, lock: 0.55 },
    cda: 1.0, down: 1.1,
    engine: {
      cyl: 4, idle: 1500, redline: 7100, limit: 7500, inertia: 0.11,
      torque: [[0, 90], [1500, 180], [2500, 330], [3500, 470], [4500, 500], [5500, 468], [6500, 382], [7200, 310], [7600, 200]],
      turbo: 1,
    },
    gears: [-3.0, 0, 3.0, 2.18, 1.66, 1.31, 1.06, 0.88],
    final: 4.5,
    shiftTime: 0.09, shiftUp: 6750, shiftDown: 4500,
    box: { hx: 0.86, y0: -0.24, y1: 0.46, y2: 0.98, zf: 2.0, zr: -2.02, roofF: 0.3, roofR: -1.3, roofX: 0.6 },
  },
};

/** Surfaces: grip, how slip builds, and rolling drag. What sinking into them costs comes on top, from soil.js. */
// How the game treats you. assist: the slide control, traction and brake aids. guide: steers you back towards
// the road and slows you for corners that are too tight. grip: a multiplier. dent: how easily the car breaks.
// hurt: how much a broken car shows it in the way it drives. power: power slides, big and held for you, that keep their speed.
// The rest is what a keyboard needs, and Real does without. calm: a tap on the arrows bends a slide instead of throwing
// the tail about. steady: takes the wag out of the tail. care: how much of the guide there is for those who ask for it. stop: stronger brakes. bite: turns in better. soft: takes jumps on its springs, not on its belly.
export const MODES = {
  arcade: { name: 'Arcade', assist: 1, guide: 1, power: 1, grip: 1.10, dent: 0.3, hurt: 0, calm: 1, steady: 0, care: 0, stop: 1, bite: 1, soft: 1 },
  rally: { name: 'Rally', assist: 1, guide: 0, power: 0.65, grip: 1, dent: 0.7, hurt: 0.25, calm: 0.85, steady: 0.85, care: 0.9, stop: 0.8, bite: 1, soft: 0.8 },
  real: { name: 'Real', foot: 0.8, assist: 0.6, guide: 0, power: 0, grip: 0.96, dent: 1.15, hurt: 1, calm: 0, steady: 0, care: 0, stop: 0, bite: 0, soft: 0 },
};
// How hard it is, on top of the mode. slow: the car brakes for corners by itself. edge: nudges you back from the edge of the road.
// follow: how closely an Arcade slide keeps to the bend. sign: says when to brake. dent: how easily the car breaks. Real has no levels.
export const LEVELS = {
  easy: { name: 'Easy', slow: 1, edge: 1, follow: 1, sign: true, dent: 1 },
  medium: { name: 'Medium', slow: 0, edge: 0.5, follow: 0.8, sign: true, dent: 1 },
  hard: { name: 'Hard', slow: 0, edge: 0, follow: 0.55, sign: false, dent: 1.4 },
};
// What is under the bonnet. torque: times the car's own. gear: longer gears, to make use of it. top: how fast slides pull up to.
// shove: a push down the road on top (m/s2), where the driving is for fun: loose ground cannot take all that power through the tyres. stop: brakes to match.
export const ENGINES = {
  stock: { name: 'Standard', torque: 1, gear: 1, top: 1, shove: 0, stop: 1 },
  tuned: { name: 'Tuned', torque: 1.36, gear: 0.93, top: 1.13, shove: 1.6, stop: 1.08 },
  monster: { name: 'Monster', torque: 1.8, gear: 0.84, top: 1.3, shove: 3.4, stop: 1.18 },
};
export const NO_LEVEL = { name: '', slow: 0, edge: 0, follow: 0, sign: false, dent: 1 };
export const SURF = {
  gravel: { mu: 1.0, peak: 0.16, tail: 1.27, drag: 0.018 },
  mud: { mu: 0.87, peak: 0.19, tail: 1.25, drag: 0.020 },
  grass: { mu: 0.74, peak: 0.19, tail: 1.3, drag: 0.045 },
  snow: { mu: 0.80, peak: 0.20, tail: 1.2, drag: 0.022 },      // packed, on studded tyres
  deep: { mu: 0.64, peak: 0.24, tail: 1.22, drag: 0.030 },     // the bank beside the road
  sand: { mu: 0.76, peak: 0.24, tail: 1.16, drag: 0.032 },     // dry and loose: no bite, but it never lets go suddenly
  // wet: what rain takes away. play: the same surface where the driving is for fun, so that a slide carries on across the join.
  tar: { mu: 1.13, peak: 0.13, tail: 1.2, drag: 0.012, wet: 0.13, play: { mu: 1.03, peak: 0.155, tail: 1.26, drag: 0.012, wet: 0.08 } },
  cob: { mu: 0.94, peak: 0.145, tail: 1.24, drag: 0.016, wet: 0.2, play: { mu: 1.02, peak: 0.16, tail: 1.27, drag: 0.015, wet: 0.1 } },
  clay: { mu: 1.0, peak: 0.155, tail: 1.25, drag: 0.016, wet: 0.2, play: { mu: 1.0, peak: 0.16, tail: 1.27, drag: 0.016, wet: 0.1 } },
  pale: { mu: 0.92, peak: 0.185, tail: 1.25, drag: 0.024, wet: 0.03 },
  wood: { mu: 0.96, peak: 0.15, tail: 1.24, drag: 0.014, wet: 0.24, play: { mu: 1.0, peak: 0.16, tail: 1.27, drag: 0.014, wet: 0.1 } },
};
