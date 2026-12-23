// Time of day and weather, chosen separately and combined here into one description of the light.
export const TIMES = { evening: 'Evening', day: 'Midday', night: 'Night' };
export const WEATHERS = { dry: 'Dry', rain: 'Rain', snow: 'Snow' };

// Where the sun sits in each sky photo.
const PHOTO = { golden: { srcAz: 229.8, srcEl: 7.27 }, day: { srcAz: 214.26, srcEl: 47.89 }, grey: { srcAz: 209.61, srcEl: 22.89 } };

// az: where the sun stands. Roads mostly run towards 0, so near 90 it lights the car from the side
// and shines into your eyes only on the odd bend.
const BASE = {
  file: 'day', el: 44, az: 108, sun: [1, 0.93, 0.82], power: 10.5, sky: 1.15, tint: [1, 1, 1], sat: 1, env: 1, ground: [0.19, 0.18, 0.12],
  fog: [0.52, 0.62, 0.76], fogSun: [0.45, 0.4, 0.3], density: 0.0007, fall: 0.009, ambient: [0.3, 0.35, 0.4], ev: [0.44, 2.3], disc: 1,
  night: 0, stars: 0, aurora: 0, lamp: 0.35, head: 0, haze: 0.4, satur: 1.06, storm: 0,
};

const SET = {
  'evening-dry': { file: 'golden', el: 19, az: 74, sun: [1.0, 0.72, 0.42], power: 12, sky: 1.55, env: 1.5, ground: [0.17, 0.14, 0.085], fog: [0.40, 0.43, 0.47], fogSun: [1.05, 0.72, 0.38], density: 0.00115, fall: 0.011, lamp: 1.6 },
  'evening-rain': { file: 'grey', el: 15, az: 76, sun: [1.0, 0.56, 0.32], power: 3.6, sky: 0.62, tint: [1.16, 0.90, 0.80], env: 0.85, ground: [0.11, 0.09, 0.07], fog: [0.40, 0.35, 0.34], fogSun: [0.75, 0.38, 0.16], density: 0.0030, fall: 0.012, ambient: [0.24, 0.23, 0.25], lamp: 8, storm: 0.35 },
  'evening-snow': { file: 'golden', el: 15, az: 76, sun: [1.0, 0.68, 0.44], power: 9.5, sky: 1.45, tint: [1.10, 0.98, 0.94], env: 1.0, ground: [0.42, 0.39, 0.40], fog: [0.50, 0.49, 0.56], fogSun: [0.85, 0.52, 0.28], density: 0.0014, fall: 0.012, ambient: [0.36, 0.36, 0.42], ev: [0.42, 2.0], lamp: 4 },
  'day-dry': { file: 'day' },
  'day-rain': { file: 'grey', el: 40, az: 116, sun: [0.86, 0.92, 1.0], power: 1.5, sky: 0.85, env: 0.95, ground: [0.13, 0.13, 0.11], fog: [0.58, 0.62, 0.66], fogSun: [0.12, 0.12, 0.12], density: 0.0032, fall: 0.012, lamp: 7, storm: 0.2 },
  'day-snow': { file: 'grey', el: 30, az: 112, sun: [1.0, 0.95, 0.88], power: 4.6, sky: 1.05, tint: [1.04, 1.02, 1.02], env: 0.95, ground: [0.55, 0.58, 0.64], fog: [0.72, 0.77, 0.84], fogSun: [0.22, 0.20, 0.17], density: 0.0034, fall: 0.012, ambient: [0.44, 0.46, 0.50], ev: [0.42, 2.0], lamp: 6 },
  'night-dry': { file: 'day', el: 36, az: -34, sun: [0.60, 0.72, 1.0], power: 1.9, sky: 0.042, tint: [0.55, 0.72, 1.25], sat: 0.55, env: 1.5, ground: [0.008, 0.010, 0.015], fog: [0.018, 0.026, 0.044], fogSun: [0.020, 0.025, 0.040], density: 0.0014, stars: 1 },
  'night-rain': { file: 'grey', el: 40, az: 25, sun: [0.62, 0.74, 1.0], power: 0.7, sky: 0.028, tint: [0.72, 0.84, 1.15], sat: 0.5, env: 1.6, ground: [0.006, 0.008, 0.011], fog: [0.018, 0.023, 0.034], fogSun: [0.004, 0.005, 0.008], density: 0.0036, haze: 1.0, storm: 1 },
  'night-snow': { file: 'day', el: 34, az: -34, sun: [0.60, 0.74, 1.0], power: 1.35, sky: 0.034, tint: [0.60, 0.78, 1.2], sat: 0.5, env: 1.4, ground: [0.026, 0.033, 0.046], fog: [0.030, 0.040, 0.060], fogSun: [0.018, 0.022, 0.034], density: 0.0026, stars: 0.8, aurora: 1, haze: 0.8 },
};
const NIGHT = { night: 1, disc: 1, ambient: [0.024, 0.032, 0.048], ev: [0.62, 1.7], lamp: 26, head: 1, satur: 1.0 };

/** heavy: 0 a few drops or flakes, 0.5 a proper shower, 1 a downpour or a blizzard. */
export function conditions(time, weather, heavy = 0.5) {
  if (!TIMES[time]) time = 'evening'; if (!WEATHERS[weather]) weather = 'dry';
  const key = `${time}-${weather}`, c = { ...BASE, ...(time === 'night' ? NIGHT : {}), ...SET[key] };
  const h = heavy, m = { ...PHOTO[c.file], ...c, key, time, weather, heavy: h, wet: weather === 'rain' ? 1 : 0, snow: weather === 'snow' ? 1 : 0, rain: 0, fall3: 0, wind: 0.5, cloud: weather !== 'dry' ? 0 : time === 'day' ? 0.72 : time === 'evening' ? 0.45 : 0.5, heat: weather === 'dry' && time !== 'night' ? 1 : 0 }, up = (lo, mid, hi) => (h < 0.5 ? lo + (mid - lo) * h * 2 : mid + (hi - mid) * (h * 2 - 1));
  if (m.wet && h < 0.4) m.cloud = 0.6; if (m.wet) { m.rain = up(0.10, 0.8, 1.75); m.density *= up(0.45, 1, 3.4); m.power *= up(2.3, 1, 0.45); m.sky *= up(1.25, 1, 0.72); m.storm *= up(0, 1, 3.2); m.wind = up(0.4, 0.9, 1.8); }
  if (m.snow) { m.fall3 = up(0.08, 0.7, 2.0); m.density *= up(0.35, 1.15, 8.5); m.power *= up(1.55, 1, 0.34); m.sky *= up(1.1, 1, 0.8); m.wind = up(0.25, 0.8, 3.4); m.stars *= up(1.2, 1, 0); m.aurora *= up(1.2, 1, 0); }
  return m;
}

const NUM = ['sat', 'env', 'fall', 'disc', 'night', 'stars', 'aurora', 'lamp', 'head', 'haze', 'satur', 'storm', 'rain', 'fall3', 'wind', 'cloud', 'heat', 'snow', 'wet', 'heavy'], GEO = ['sky', 'density'], LIN3 = ['sun', 'tint'], GEO3 = ['ground', 'fog', 'fogSun', 'ambient', 'ev'];
const lin = (a, b, t) => a + (b - a) * t, geo = (a, b, t) => Math.exp(lin(Math.log(Math.max(a, 1e-4)), Math.log(Math.max(b, 1e-4)), t));
/** The light part of the way from one set of conditions to another. The sky keeps both photos and a mix. */
export function blend(a, b, t) {
  const m = { ...(t < 0.5 ? a : b) }; for (const k of NUM) m[k] = lin(a[k], b[k], t); for (const k of GEO) m[k] = geo(a[k], b[k], t); for (const k of LIN3) m[k] = a[k].map((v, i) => lin(v, b[k][i], t)); for (const k of GEO3) m[k] = a[k].map((v, i) => geo(v, b[k][i], t));
  const one = (c, el, az) => ({ file: c.file, srcAz: c.srcAz, srcEl: c.srcEl, el, az });
  if (a.night !== b.night) { // the sun goes down before the moon comes up
    const c = t < 0.5 ? a : b; m.el = c.el; m.az = c.az; m.sun = c.sun; m.power = Math.max(0.02, c.power * Math.min(1, Math.abs(1 - 2 * t) * 1.15)); m.skyA = one(a, a.el, a.az); m.skyB = one(b, b.el, b.az); m.photo = c;
    const down = Math.min(1, t * 2.2); if (t < 0.5) { m.el = lin(a.el, 5, down * down); m.sun = a.sun.map((v, i) => v * lin(1, [1.05, 0.62, 0.34][i], down)); m.skyA.el = m.el; }
  } else { m.el = lin(a.el, b.el, t); m.az = lin(a.az, b.az, t); m.power = geo(a.power, b.power, t); m.skyA = one(a, m.el, m.az); m.skyB = one(b, m.el, m.az); }
  m.mix = t; return m;
}
/** The three moods of the first version, still found in saved settings and old links. */
export const fromMood = (m) => ({ golden: ['evening', 'dry'], day: ['day', 'dry'], grey: ['day', 'rain'] })[m];
