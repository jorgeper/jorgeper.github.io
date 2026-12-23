// Gravel Rally: loads the world, then runs title screen, driving and pause around one frame loop.
import * as THREE from 'three';
import { U, setPlaces } from './render/shared.js';
import { conditions, fromMood } from './render/conditions.js';
import { Weather } from './render/weather.js';
import { Lamps } from './car/lamps.js';
import { Storm } from './fx/storm.js';
import { Wind } from './fx/wind.js';
import { SunShadows } from './render/shadows.js';
import { Sky } from './render/sky.js';
import { Pipeline } from './render/pipeline.js';
import { CarMirror } from './render/car-mirror.js';
import { CameraRig, VIEWS } from './render/camera-rig.js';
import { Inside } from './game/inside.js';
import { PLACES } from './world/places.js';
import { Land } from './world/terrain-height.js';
import { Jobs } from './world/jobs.js';
import { loadGround, makeGroundMaterials } from './world/ground-material.js';
import { TerrainMesh } from './world/terrain-mesh.js';
import { RoadMesh } from './world/road-mesh.js';
import { Vegetation, loadPlants, plantMore, setDetail } from './world/vegetation.js';
import { Birds } from './world/birds.js';
import { Animals } from './world/animals.js';
import { Sights, loadSights } from './world/sights.js';
import { Props, SERVICE_EVERY } from './world/props.js';
import { Car, STEP } from './car/physics.js';
import { CARS, MODES, LEVELS, ENGINES } from './car/specs.js';
import { AutoDriver } from './car/driver.js';
import { CarModel } from './car/model.js';
import { Crash } from './car/crash.js';
import { Cake } from './car/cake.js';
import { Effects } from './fx/effects.js';
import { GameAudio } from './audio/audio.js';
import { Notes } from './game/notes.js';
import { Hud } from './game/hud.js';
import { Input } from './game/input.js';
import { Tape } from './game/replay.js';
import { Director } from './game/director.js';
import { Theatre } from './game/theatre.js';
import { Keys } from './game/keys.js';
import { Parade } from './game/parade.js';
import { BlackBox } from './game/telemetry.js';
import { Score } from './game/score.js';
import { clamp, damp, lerp, sat } from './core/util.js';

const $ = (i) => document.getElementById(i), params = new URLSearchParams(location.search);
const save = (() => { let d = {}; try { d = JSON.parse(localStorage.getItem('gravel.v1')) || {}; } catch { /* private window */ } return { d, put(k, v) { d[k] = v; try { localStorage.setItem('gravel.v1', JSON.stringify(d)); } catch { /* fine without */ } } }; })();
const START = 84, newSeed = () => 1 + Math.floor(Math.random() * 9000); let seed = +(params.get('seed') || newSeed());
// The sliders, 0 to 1. The halfway mark is a normal forest stage.
const PRESETS = { gentle: { puddles: 0.3, bumps: 0.3, jumps: 0.2, mud: 0.3, slides: 0.35, fx: 0.45, wind: 0.3 }, lively: { puddles: 0.65, bumps: 0.55, jumps: 0.5, mud: 0.6, slides: 0.6, fx: 0.65, wind: 0.5 }, mudbath: { puddles: 1, bumps: 0.7, jumps: 0.75, mud: 1, slides: 0.85, fx: 1, wind: 0.75 } };
const WORDS = { roads: ['Gravel only', 'A few', 'Mixed', 'Many kinds', 'Always changing'], sights: ['None', 'A few', 'Some', 'Lots', 'Everywhere'], puddles: ['None', 'A few', 'Some', 'Lots', 'Everywhere'], bumps: ['Smooth', 'Gentle', 'Bumpy', 'Rough', 'Huge'], jumps: ['None', 'A few', 'Some', 'Lots', 'Non-stop'], mud: ['None', 'A little', 'Some', 'Lots', 'Everywhere'], slides: ['Tidy', 'Planted', 'Loose', 'Sideways', 'Full drift'], fx: ['Subtle', 'Light', 'Full', 'Big', 'Enormous'], wind: ['Still', 'Breezy', 'Windy', 'Gusty', 'Storm'], mist: ['Clear', 'Thin', 'Drifting', 'Thick', 'Lost in it'],
  heavy: ['A few drops', 'Light', 'Steady', 'Heavy', 'Downpour'], change: ['Stays the same', 'Rarely', 'Now and then', 'Often', 'All the time'], tour: ['Stay here', 'Rarely', 'Now and then', 'Often', 'All the time'] };
const SNOWY = ['Flurries', 'Light', 'Steady', 'Heavy', 'Blizzard'], MODETXT = { arcade: 'mega slides, hard to break', rally: 'big slides, real damage', real: 'less grip, little help, damage counts' }, LEVELTXT = { easy: 'brakes for you', medium: 'you brake, a sign says when', hard: 'no sign, no help, breaks sooner' };
const TRIP = { mist: 0.45, heavy: 0.5, change: 0.45, tour: 0.5, roads: 0.6, sights: 0.5 };      // rain and snowfall, how often the weather turns, how often the scenery does, how much of the road is not gravel, how much there is to see
const amount = (v) => (v < 0.5 ? v * 2 : 1 + (v - 0.5) * 2.4);
const TIERS = { ultra: { msaa: 4, reflect: true, motion: 0.55, shadow: [4096, 4096, 4096], grass: 1.7, grassR: 84, dpr: 2, dust: 1.25, drops: 72, near: 1.4, sim: 'high', ultra: true }, high: { cube: true, msaa: 4, reflect: true, motion: 0.55, shadow: [2048, 4096, 4096], grass: 1, grassR: 62, dpr: 2, dust: 1, drops: 48, near: 1, sim: 'high' }, med: { msaa: 2, reflect: true, motion: 0.55, shadow: [2048, 2048, 2048], grass: 0.55, grassR: 48, dpr: 1.25, dust: 0.8, drops: 28, near: 0.75, sim: 'med', mp: 3, lite: true }, low: { msaa: 0, reflect: false, motion: 0.5, shadow: [1024, 2048, 1024], grass: 0.3, grassR: 34, dpr: 1, dust: 0.6, drops: 14, near: 0.5, sim: 'low', mp: 1.6, lite: true } };

let steps = 0; const TOTAL = 44;
const step = (t) => { steps++; document.querySelector('#bar i').style.width = Math.min(98, 2 + (steps / TOTAL) * 96) + '%'; if (t) $('loadtxt').textContent = t; };
const fail = (t) => { $('loadtxt').textContent = t; document.querySelector('#bar').hidden = true; };

async function boot() {
  const canvas = $('view'); let renderer;
  try { renderer = new THREE.WebGLRenderer({ canvas, antialias: false, powerPreference: 'high-performance', stencil: false }); } catch { fail('This game needs WebGL 2, which this browser has turned off.'); return; }
  const gl = renderer.getContext(), dbg = gl.getExtension('WEBGL_debug_renderer_info'), gpu = dbg ? gl.getParameter(dbg.UNMASKED_RENDERER_WEBGL) : '', touch = matchMedia('(pointer:coarse)').matches;
  const guess = touch ? 'low' : /RTX (40|50)[89]0/i.test(gpu) ? 'ultra' : /RTX|Radeon RX|Radeon Pro|Apple M|GTX 1[06-9]|Arc/i.test(gpu) ? 'high' : 'med', setting = params.get('gfx') || save.d.gfx || 'auto', Q = { ...TIERS[setting === 'auto' ? save.d.auto_gfx || guess : setting] || TIERS.med };
  setDetail(Q.near); renderer.shadowMap.enabled = true; renderer.shadowMap.type = THREE.PCFShadowMap; renderer.toneMapping = THREE.NoToneMapping; renderer.outputColorSpace = THREE.LinearSRGBColorSpace;
  const scene = new THREE.Scene(), root = new THREE.Group(); scene.add(root); const camera = new THREE.PerspectiveCamera(50, 2, 0.3, 9000); camera.layers.enable(1);
  const old = fromMood(params.get('mood') || (save.d.time ? '' : save.d.mood)) || []; let time = params.get('time') || old[0] || save.d.time || 'evening', weather = params.get('weather') || old[1] || save.d.weather || 'dry', cond = conditions(time, weather), place = PLACES[params.get('place')] ? params.get('place') : PLACES[save.d.place] ? save.d.place : 'forest';
  const tune = { ...TRIP, ...PRESETS.lively, ...save.d.tune }; for (const k in tune) if (params.has(k)) tune[k] = sat(+params.get(k)); else if (!(tune[k] >= 0 && tune[k] <= 1)) tune[k] = PRESETS.lively[k] ?? TRIP[k] ?? 0.5;
  // Settings and addresses from before jumps had a slider of their own: they follow the bumps, and an old address still gives its old road.
  if (!params.has('jumps') && (params.has('bumps') || (save.d.tune && save.d.tune.jumps === undefined))) { const p = Object.values(PRESETS).find((p) => Object.keys(p).every((k) => k === 'jumps' || p[k] === tune[k])); tune.jumps = p ? p.jumps : tune.bumps; } const oldJumps = params.has('bumps') && !params.has('jumps') ? tune.jumps : -1;
  const worldOpts = () => ({ place, tour: tune.tour < 0.05 ? 0 : tune.tour, puddles: amount(tune.puddles), bumps: amount(tune.bumps), jumps: tune.jumps === oldJumps ? undefined : amount(tune.jumps), mud: amount(tune.mud), roads: tune.roads < 0.05 ? 0 : tune.roads * 1.6, sights: tune.sights < 0.05 ? 0 : tune.sights * 2, wet: tune.change < 0.05 ? cond.wet : 0, snow: tune.change < 0.05 ? cond.snow : 0 });
  const land = new Land(seed, worldOpts()), jobs = new Jobs(seed, Math.max(2, Math.min(5, (navigator.hardwareConcurrency || 4) - 2)), worldOpts());
  const wx = new Weather(land); wx.begin(place); cond = wx.set(time, weather, tune.heavy); const shadows = new SunShadows(scene, Q), sky = new Sky(renderer, scene), pipe = new Pipeline(renderer, Q), rig = new CameraRig(camera, land), hud = new Hud(), keys = new Keys(save.d.keys, (m) => save.put('keys', m)), input = new Input(keys), audio = new GameAudio();
  let carId = params.get('car') || save.d.car || 'mk2'; if (!CARS[carId]) carId = 'mk2';
  const car = new Car(CARS[carId], land), ai = new AutoDriver(car, 0.85), notes = new Notes(land); land.road.ensure(1500); car.place(+(params.get('s') || START), 0);
  const aniso = renderer.capabilities.getMaxAnisotropy(), model = new CarModel(renderer, !!Q.lite);
  const [ground, plants, walls] = await Promise.all([loadGround(Math.min(aniso, 8), step), loadPlants(4, step), loadSights(Math.min(aniso, 8), step), sky.ready().then(() => step()), model.setSpec(car.spec).then(() => step()), document.fonts ? Promise.race([Promise.all(['700 italic 40px', '700 40px', '600 20px', '500 20px'].map((f) => document.fonts.load(f + ' "Barlow Condensed"'))), new Promise((r) => setTimeout(r, 1500))]) : 0]);
  plantMore(plants, renderer); window.__plants = plants; const mats = makeGroundMaterials(ground), terrain = new TerrainMesh(root, jobs, mats.terrain), road = new RoadMesh(root, jobs, mats.road), veg = new Vegetation(root, jobs, plants, { grass: Q.grass, grassR: Q.grassR }); root.add(model.group);
  const fx = new Effects(renderer, pipe, land, scene, Q.sim, Q.drops); fx.amount = Q.dust; const inside = new Inside({ renderer, pipe, fx, rig, model, scene, camera }); const crash = new Crash(car, model, veg, fx, root, land), props = new Props(root, land, crash.debris, fx), lamps = new Lamps(scene, Q), storm = new Storm(sky, audio), cake = new Cake(model), birds = new Birds(scene, land, audio), wind = new Wind(scene, land, fx, pipe, audio, Q.ultra ? 2 : Q.sim === 'high' ? 1 : 0); let mirror = Q.ultra || Q.cube ? new CarMirror(renderer, scene) : null; const sights = new Sights(root, land, walls, ground), beasts = new Animals(scene, land, veg, audio); crash.props = props; crash.sights = sights; hud.setCar(car.spec); step('Growing trees');

  const origin = new THREE.Vector3(), pose = { pos: new THREE.Vector3(), q: new THREE.Quaternion(), X: new THREE.Vector3(), Y: new THREE.Vector3(), Z: new THREE.Vector3() }, cm = new THREE.Matrix4(), cmp = new THREE.Matrix4(), q2 = new THREE.Quaternion(), one = new THREE.Vector3(1, 1, 1), ahead = new THREE.Vector3(), camO = { pan: 0 };
  // state: title | count | drive | pause | replay
  const G = { state: 'title', frozen: false, dist: 0, s0: 0, far: 0, time: 0, best: save.d.best || 0, fade: 1, fadeTo: 1, build: 0, stuck: 0, slide: null, air: 0, count: 0, said: 0, near: new Map(), wet: 0, newBest: false };
  let last = performance.now(), acc = 0;

  function size() { const w = innerWidth || 1, h = innerHeight || 1, d = Math.min(devicePixelRatio || 1, Q.dpr, Math.sqrt((Q.mp || 99) * 1e6 / (w * h))); renderer.setPixelRatio(d); renderer.setSize(w, h, false); pipe.setSize(Math.round(w * d), Math.round(h * d)); camera.aspect = w / h; camera.updateProjectionMatrix(); if (G.state === 'title') titleShot(); }
  const titleShot = () => { const wide = innerWidth > 760; rig.orbit = { a: -0.72, spin: 0.045, r: wide ? 6.1 : 8.2, h: 0.95, fov: 34, ly: wide ? 0.12 : -0.75, shift: wide ? -1.25 : 0 }; };

  // ---- drive control ---------------------------------------------------------------------------
  function control(dt) {
    const i = input.poll(dt, car.speed), o = car.input; o.steer = i.steer; o.hand = i.hand;
    if (car.auto) { // one pedal set: braking to a stop and holding on selects reverse
      if (car.gear === 0) { o.throttle = i.brake; o.brake = i.throttle; if (i.throttle > 0.3 && car.vF > -1.2) { car.gear = 2; } } else { o.throttle = i.throttle; o.brake = i.brake; if (i.brake > 0.5 && car.vF < 0.8 && car.shiftT <= 0) { G.rev = (G.rev || 0) + dt; if (G.rev > 0.22) { car.gear = 0; G.rev = 0; } } else G.rev = 0; }
    } else { o.throttle = i.throttle; o.brake = i.brake; }
  }
  function recover(repair = true, why = 'key') { if (G.fadeTo === 0) return; pts.lose('reset'); box.note('reset', { why, lat: Math.round(car.lat || 0), broken: Math.round(car.damage.total * 100) }); G.fadeTo = 0; G.after = () => { const s = Math.max(START, car.s - (car.speed > 3 ? 6 : 2)); car.place(s, 0); car.vel.x = car.Z.x * 7; car.vel.z = car.Z.z * 7; for (const w of car.wheels) w.w = 7 / car.spec.wheelR; if (repair) crash.reset(); fx.reset(); wind.clear(); notes.reset(s - 1); G.stuck = 0; G.slide = null; G.last = undefined; G.look = G.slow = 0; rig.wreck = null; rig.snap = true; pipe.first = true; tape.cut(); if (G.crashed) { audio.say(['back']); G.crashed = false; } }; }
  // ---- the world: rebuilt whenever the road itself has to change -------------------------------------
  /** Build the land again from its seed, ready to be driven at s. */
  function relay(s) { const o = worldOpts(); G.opts = JSON.stringify(o); land.reset(seed, o); jobs.reset(seed, o); for (const p of [terrain, road, veg, props, birds, sights, beasts]) p.clear(); crash.clearWorld(); car.ruts.clear(); land.road.ensure(s + 2600); if (s > 1500) land.road.trim(s - 900); jobs.setRange(Math.max(0, Math.floor(s) - 900), Math.floor(s) + 2600); G.trim = undefined; G.low = Math.max(0, Math.floor(s) - 900); }
  /** Move the picture to s, building only what is not there. */
  function travel(s) { if (s - 180 < (G.low || 0) && (G.low || 0) > 0) relay(s); else land.road.ensure(s + 2600); G.build = performance.now(); G.fade = 0; G.fadeTo = 0; G.after = null; $('building').hidden = false; }
  /** Lay a road from scratch. Same seed: same route, so the car can stay where it is. */
  function rebuild(s = START, sd = seed) {
    seed = sd; relay(s); tape.clear();
    car.place(s, 0); fx.reset(); wind.clear(); car.ruts.clear(); notes.reset(s - 1); G.trim = undefined; G.last = undefined; G.stuck = 0; G.slide = null; G.look = G.slow = 0; rig.wreck = null; rig.side = null; rig.snap = true; U.uFogHeight.value = car.pos.y; G.build = performance.now(); G.fade = G.fadeTo = 0; G.after = null; $('building').hidden = G.state === 'title';
  }
  const laid = () => { const p = car.pos, i = Math.floor(car.s / 32); for (let k = -1; k < 10; k++) { const c = road.chunks.get(i + k); if (i + k >= 0 && (!c || !c.mesh)) return false; } return terrain.complete && veg.nearReady(p.x, p.z, 170); };
  function newRun() { tape.clear(); wx.begin(place); if (wx.b || wx.a.time !== time || wx.a.weather !== wx.fit(weather)) cond = wx.set(time, weather, tune.heavy); crash.reset(); crash.debris.clear(); fx.reset(); wind.clear(); car.ruts.clear(); model.S.uDirt.value = 0; model.S.uDust.value = 0; model.S.uBugs.value = 0; cake.clear(); G.over = 0; G.ended = false; pts.reset(); G.stats = { slide: 0, deg: 0, air: 0, close: 99, top: 0, bugs: 0 }; car.place(START, 0); notes.reset(START); G.dist = 0; G.time = 0; G.last = undefined; G.newBest = false; G.stuck = 0; G.service = 0; G.look = G.slow = 0; rig.wreck = null; }

  /** The camera chosen last time, by name. */
  const viewOf = () => { const n = save.d.cam ?? ['Chase', 'Helicopter', 'Close', 'Bonnet', 'Trackside'][save.d.view || 0]; return Math.max(0, VIEWS.findIndex((v) => v.name === n)); }, seat = (n) => { save.put('cam', n); $(n === 'Cockpit' ? 'from-in' : 'from-out').checked = true; };
  async function begin() {
    if (G.state !== 'title') return; G.state = 'wait'; $('go').disabled = true; $('go').textContent = 'Starting the engine'; const a = audio.start(carId).catch(() => {}); await Promise.race([a, new Promise((r) => setTimeout(r, 9000))]); $('go').disabled = false; $('go').textContent = 'Drive'; $('go').blur();
    audio.setCar(carId); audio.voiceOn = save.d.voice !== false; audio.mute(save.d.sound === false); audio.fade(1); newRun(); $('menu').classList.add('off'); $('hud').hidden = false; if (touch) { $('touch').hidden = false; document.body.classList.add('touch'); } rig.orbit = null; rig.view = viewOf(); if (inside.wanted) await inside.load(); rig.snap = true; pipe.first = true; G.state = 'count'; G.count = 3.35; G.cn = 4; car.gear = 1; audio.say(['go'], true); input.take(); hud.hint(touch ? '' : `${keys.driving} to drive, ${keys.say('hand')} for the handbrake`); G.hintT = 7;
  }
  function pause(on) { if (on && G.build) return; $('p-replay').disabled = !theatre.worth; if (on && (G.state === 'drive' || G.state === 'count')) { G.was = G.state; G.state = 'pause'; audio.fade(0, 0.15); $('runinfo').textContent = `${(G.dist / 1000).toFixed(1)} km driven. Best so far ${(Math.max(G.best, G.dist) / 1000).toFixed(1)} km.`; $('p-world').append($('world')); $('runs').hidden = true; $('world').prepend($('engines')); $('pause').showModal(); $('p-go').focus(); } else if (!on && G.state === 'pause') { if ($('pause').open) $('pause').close(); G.state = G.was; if (roadChanged()) rebuild(Math.max(START, car.s)); audio.fade(1); input.k.clear(); last = performance.now(); } }
  // ---- watching it again ------------------------------------------------------------------------------
  function watch(from) { if (!theatre.worth || G.build) return; if (G.state !== 'pause') pause(true); if (G.state !== 'pause') return; $('pause').close(); $('hud').hidden = true; $('touch').hidden = true; hud.hint(''); theatre.open(from); last = performance.now(); }
  /** One small step with nothing drawn: enough for dust, ruts and mud to form. */
  function roll(dt) {
    pose.pos.copy(car.pos); pose.q.copy(q2.copy(car.q)); pose.X.set(1, 0, 0).applyQuaternion(pose.q); pose.Y.set(0, 1, 0).applyQuaternion(pose.q); pose.Z.set(0, 0, 1).applyQuaternion(pose.q); model.update(car, pose, dt); U.uCarPos.value.copy(pose.pos).sub(origin); U.uTime.value += dt; crash.update(dt, origin); fx.update(dt, car, model, camera, origin, shadows); cake.update(dt, car, fx, fx.soil, wx.now, fx.mudCol);
  }
  /** Nobody is steering, so the picture may cost more than a game can afford. */
  let plain = null; function cinema(on) {
    if (on === !!plain) return; if (on) { plain = { ultra: Q.ultra, reflect: Q.reflect, msaa: Q.msaa, motion: Q.motion, scale: pipe.scale, amount: fx.amount, fine: shadows.fine }; Object.assign(Q, { ultra: true, reflect: true, msaa: Math.max(4, Q.msaa), motion: 1 }); pipe.fine = true; pipe.scale = clamp(Math.sqrt((guess === 'ultra' ? 9.6e6 : guess === 'high' ? 5.5e6 : 2.2e6) / (pipe.w * pipe.h)), 0.6, 1.5); fx.amount = Math.max(1.5, fx.amount); shadows.fine = true; if (!mirror) mirror = new CarMirror(renderer, scene); mirror.full = true; } else { const { scale, amount, fine, ...q } = plain; Object.assign(Q, q); pipe.scale = scale; pipe.fine = false; fx.amount = amount; shadows.fine = fine; if (!Q.ultra && !Q.cube && mirror) { model.S.uCube.value = 0; mirror = null; } } if (!on) plain = null; pipe.W = 0; pipe.setSize(pipe.w, pipe.h); perf.t = perf.n = 0;
  }
  const tape = new Tape(car, crash, wx, land), theatre = new Theatre({ G, car, tape, dir: Object.assign(new Director(tape, land, veg), { seat: () => inside.cockpit.ready }), inside, rig, crash, props, fx, wind, cake, wx, model, pipe, audio, travel, roll, cinema, leave() { G.state = 'pause'; audio.fade(0, 0.15); if (G.ended) { pipe.first = true; input.take(); lookAt(true); return; } $('hud').hidden = false; if (touch) $('touch').hidden = false; pipe.first = true; $('pause').showModal(); $('p-go').focus(); input.k.clear(); input.take(); } });
  const box = new BlackBox({ G, car, land, input, keys, hud, fx, info: () => ({ car: carId, mode, level: mode === 'real' ? '' : level, engine: engineNow(), run: pts.clock ? 'clock' : 'free', place, time: wx.a.time, weather: wx.a.weather, view: inside.on ? 'Cockpit' : VIEWS[rig.view].name, tune: { ...tune }, seed, gfx: setting, fine: +pipe.scale.toFixed(1), screen: `${innerWidth}x${innerHeight}`, gpu, keys: keys.map, pad: !!input.pad, gears: car.auto ? 'auto' : 'manual', sound: !audio.muted, voice: audio.voiceOn, map: !$('map').hidden }) }); box.find();
  // ---- how it ended up ---------------------------------------------------------------------------------
  const pts = new Score({ G, car, land, hud, audio, box, props, save, wx, every: SERVICE_EVERY, mode: () => mode, level: () => (mode === 'real' ? '' : level) });
  const parade = new Parade({ G, rig, car, crash, cake, model, pts, better: () => openSide() });
  /** last: the run is over. Otherwise just a look, and back to the pause menu. */
  function lookAt(last) { if (G.state !== 'pause' || G.build) return; G.ended = last; G.state = 'look'; $('pause').close(); $('hud').hidden = true; $('touch').hidden = true; hud.hint(''); crash.replaying = true; cinema(guess !== 'med' && guess !== 'low'); if (plain) Q.motion = 0; parade.open(last); pipe.first = true; last_(); }
  const last_ = () => { last = performance.now(); };
  function lookAway() { if (G.state !== 'look') return; parade.close(); cinema(false); crash.replaying = false; G.state = 'pause'; $('hud').hidden = false; if (touch) $('touch').hidden = false; pipe.first = true; input.k.clear(); input.take(); }
  /** The run is over: show what became of the car first, then the menu. */
  function finish() { pts.close(); if (G.dist > 250) lookAt(true); else toMenu(); }
  /** The clock has run out and the car has rolled to a stop. */
  function timeUp() { G.over = 0; pts.close(); keepBest(); hud.count(''); G.was = 'drive'; G.state = 'pause'; audio.fade(0, 0.4); lookAt(true); }
  /** The same road from the start, for another go at the score. */
  function again() { pts.close(); keepBest(); if ($('pause').open) { G.state = 'wait'; $('pause').close(); } if (G.state === 'look') lookAway(); hud.hint(''); rebuild(START, seed); newRun(); rig.orbit = null; rig.view = viewOf(); rig.snap = true; pipe.first = true; $('building').hidden = false; $('hud').hidden = false; if (touch) $('touch').hidden = false; G.state = 'count'; G.count = 3.35; G.cn = 4; car.gear = 1; audio.fade(1); audio.say(['go'], true); input.k.clear(); input.take(); last_(); }
  $('look-back').onclick = () => { lookAway(); $('pause').showModal(); $('p-go').click(); }; $('look-new').onclick = () => { lookAway(); toMenu(); }; $('look-replay').onclick = () => { lookAway(); watch(); }; $('look-again').onclick = $('p-again').onclick = again; $('p-look').onclick = () => lookAt(false);
  function toMenu() { pts.close(); keepBest(); if ($('pause').open) $('pause').close(); G.state = 'title'; $('hud').hidden = true; $('touch').hidden = true; $('menu').classList.remove('off'); audio.fade(0, 0.3); hud.hint(''); hud.count(''); newRun(); rig.view = 0; RUNTXT_(); $('pick').insertBefore($('world'), $('go')); $('ride').append($('engines')); $('runs').hidden = false; rebuild(START, params.has('seed') ? seed : newSeed()); titleShot(); pipe.first = true; $('go').focus(); }
  let RUNTXT_ = () => {};
  function keepBest() { pts.store(); if (G.dist > G.best) { G.best = G.dist; save.put('best', Math.round(G.best)); } }
  async function chooseCar(id) { if (id === carId || !CARS[id]) return; carId = id; save.put('car', id); car.setSpec(CARS[id]); showEngine(); car._pts = null; car.place(START, 0); ai.car = car; await model.setSpec(car.spec); crash.reset(); hud.setCar(car.spec); audio.setCar(id); applyLamps(); pipe.first = true; }
  const roadChanged = () => JSON.stringify(worldOpts()) !== G.opts;
  /** Apply time, weather and sliders. On the title screen the road is relaid at once, in a run when you carry on. */
  async function chooseSky(tm, we) { time = tm; weather = we; cond = wx.set(time, weather, tune.heavy); save.put('time', time); save.put('weather', weather); pipe.first = true; if (G.state === 'title' && roadChanged()) { rebuild(); titleShot(); } }
  function choosePlace(p) { if (!PLACES[p]) return; place = p; save.put('place', p); if (G.state === 'title') { wx.begin(p); cond = wx.set(time, weather, tune.heavy); pipe.first = true; } if (G.state === 'title' && roadChanged()) { rebuild(); titleShot(); } }
  /** Sky, light, lamps and the colour of everything that flies follow the weather and the place, every frame. */
  function applyLook(dt = 0) {
    const jump = wx.snap, m = wx.update(dt), w = wx.snowHere, d = wx.P[3], posts = w > 0.4 || m.night > 0.4; sky.apply(m, shadows, pipe.mGrade.uniforms, dt, jump); lamps.set(m, model, pipe, w); fx.look(wx); if (jump) pipe.first = true; pipe.mGrade.uniforms.uFlare.value = (Q.ultra ? 0.036 : Q.reflect ? 0.023 : 0) * (1 - m.night);
    pipe.mGrade.uniforms.uLensC.value.setRGB(lerp(lerp(0.125, 0.26, d), 0.50, w), lerp(lerp(0.092, 0.135, d), 0.53, w), lerp(lerp(0.060, 0.070, d), 0.57, w)); if (posts !== props.postOn) { props.postOn = posts; props.postI = -1; }
    model.S.uDustCol.value.setRGB(lerp(lerp(0.2415, 0.40, d), 0.62, w), lerp(lerp(0.161, 0.20, d), 0.67, w), lerp(lerp(0.092, 0.10, d), 0.74, w));
  }
  const applyLamps = () => applyLook(0);
  function applyTune() { wx.blow = tune.wind; wx.mist = tune.mist; wx.setChange(tune.change < 0.05 ? 0 : tune.change); if (wx.heavy !== tune.heavy) { if (wx.b) wx.heavy = tune.heavy; else cond = wx.set(wx.a.time, wx.a.weather, tune.heavy); } car.slide = tune.slides; fx.E = tune.fx < 0.5 ? lerp(0.3, 1, tune.fx * 2) : 1 + (tune.fx - 0.5) * 2.6; }
  G.opts = JSON.stringify(worldOpts()); applyTune();

  // ---- things worth shouting about ---------------------------------------------------------------
  const praise = (ks) => { if (G.time - G.said > 9 && Math.random() < 0.7 && audio.say([ks[(Math.random() * ks.length) | 0]])) G.said = G.time; };
  function score(dt) {
    const b = Math.abs(car.beta), deg = Math.round((b * 180) / Math.PI), S = G.slide;
    // A slide goes on through a quick change of side: swinging straight into the next one links them, and it is the metres that count.
    const pw = car.mode.power || 0, side = Math.sign(car.beta), wait = pw ? 0.7 : 0.3;
    if (b > 0.2 && car.speed > 8 && car.grounded > 0 && car.vF > 0) {
      if (!S) G.slide = { t: 0, max: 0, off: 0, m: 0, v: 0, n: 1, side }; else { S.t += dt; S.off = 0; S.m += car.speed * dt; pts.slide(S, car.speed * dt, b, car.speed); S.v = Math.max(S.v, car.speed); S.max = Math.max(S.max, deg); if (side !== S.side && b > 0.3) { S.side = side; S.n++; } }
    } else if (S) {
      S.off += dt; if (S.off > wait) { box.note('slide', { secs: +S.t.toFixed(1), m: Math.round(S.m), deg: S.max, kmh: Math.round(S.v * 3.6), links: S.n });
        if (S.t > G.stats.slide) { G.stats.slide = S.t; G.stats.deg = S.max; } G.stats.side = Math.max(G.stats.side || 0, S.m); if (S.paid) pts.slideDone(S); G.slide = null;
        const e = pw > 0.9 ? 1.7 : pw ? 1.25 : 1, m = S.m / e, k = m > 260 ? 5 : m > 160 ? 4 : m > 95 ? 3 : m > 55 ? 2 : m > 26 ? 1 : 0;      // they come easier in Arcade, so it takes more to impress
        if (k && !(crash.clock - (G.hitAt ?? -9) < 1.2)) { const best = S.m > (save.d.best_slide || 60) * 1.02; if (best) save.put('best_slide', Math.round(S.m));
          hud.pop([, 'Nice slide', 'Great slide', 'Huge slide', 'Mega slide', 'Unreal slide'][k] + (S.n > 1 ? ` \u00d7${S.n}` : ''), `${Math.round(S.m)} m sideways, ${S.max}\u00b0 at ${Math.round(S.v * 3.6)} km/h${best && k > 1 ? '. Your best yet' : ''}${k > 3 && !touch ? `. ${keys.say('replay')} to watch it` : ''}`, k > 2 ? 3.4 : 0); if (k > 1) praise(['n1', 'n2', 'n3', 'n4']); }
      }
    }
    if (fx.level.burst > 0.45 && car.speed > 9) pts.splash(fx.level.burst);
    if (fx.level.burst > 0.62 && fx.E > 0.5) { rig.bump(0.30 * fx.level.burst * Math.sqrt(fx.E)); if (G.time - (G.wetAt || -99) > 25 && G.time - G.said > 5 && Math.random() < 0.4 && audio.say([(fx.murk > 0.5 ? ['m1', 'w2'] : ['w1', 'w2', 'w3'])[(Math.random() * (fx.murk > 0.5 ? 2 : 3)) | 0]])) { G.wetAt = G.said = G.time; } }
    for (const e of car.events) if (e.type === 'jump' && e.air > 0.38) { G.stats.air = Math.max(G.stats.air, e.air); const m = pts.jump(e.air, car.speed); hud.pop(e.air > 0.9 ? 'Flying' : 'Airborne', `${Math.round(m)} m, ${e.air.toFixed(1)} s`); if (e.air > 0.75) praise(['j1', 'j2']); }
    if (car.speed > 15) for (const t of crash.near) if (t.kind === 'tree' && !t.dead) { const dx = t.x - car.pos.x, dz = t.z - car.pos.z, lz = dx * car.Z.x + dz * car.Z.z, gap = Math.abs(dx * car.X.x + dz * car.X.z) - car.spec.box.hx - t.r; if (Math.abs(lz) < 1.6 && gap < 0.45 && gap > 0 && G.time - (G.near.get(t.x) || -9) > 4) { G.near.set(t.x, G.time); if (G.near.size > 40) G.near.clear(); if (G.time - (G.hitAt2 || -9) > 1.5) G.stats.close = Math.min(G.stats.close, gap); if (G.time - (G.hitAt2 || -9) > 1.5) pts.near(gap); if (G.time - (G.hitAt2 || -9) > 1.5) hud.pop('Close', `${Math.max(1, Math.round(gap * 100))} cm from that tree`); } }
  }

  /** Warm evenings are full of insects, and headlamps draw them in. Cold keeps them away; rain and big splashes wash some off. */
  function insects(dt) { const S = G.stats, m = wx.now, P = wx.P, warm = (1 - sat(wx.snowHere * 1.6)) * (1 - 0.75 * sat(m.rain)) * (1 - 0.8 * (P[2] || 0)) * (1 + 0.5 * m.night + 0.35 * (wx.a.time === 'evening' ? 1 : 0)) * (1 - 0.45 * (P[3] || 0)); S.bugs += Math.min(car.speed, 45) * dt * 0.021 * warm * (0.4 + car.speed / 40) * Math.random() * 2; S.bugs *= 1 - dt * (0.012 * sat(m.rain) + 0.10 * fx.level.burst); model.S.uBugs.value = 0.55 * (1 - Math.exp(-S.bugs / 95)); }

  // Which side of the nose has a clear view of the wreck?
  function openSide() { const h = Math.atan2(car.Z.x, car.Z.z), score = (sd) => { const a = h + sd * 0.86, L = []; let n = 0; for (const r of [2.8, 5]) { L.length = 0; const x = car.pos.x + Math.sin(a) * r, z = car.pos.z + Math.cos(a) * r; veg.solids(x, z, 3.6, L); for (const o of L) n += (o.kind === 'rock' ? 0.2 : 1) * Math.max(0, 3.6 - Math.hypot(o.x - x, o.z - z)); } return n; }; const l = score(1), r = score(-1); return l === r ? (car.lat > 0 ? -1 : 1) : l < r ? 1 : -1; }
  // Under a roof: no sky to light the car, no rain, lamps on, and an echo.
  const roofR = {}, keepEnv = function () { this.env0 = scene.environmentIntensity; scene.environmentIntensity *= 1 - 0.94 * U.uCave.value; }, giveEnv = function () { scene.environmentIntensity = this.env0; };
  function shelter(dt) {
    const r = land.road.sample(car.s, roofR), t = Math.abs(car.lat || 0) < r.hw + 1.2 ? r.roof || 0 : 0, c = U.uCave; c.value = rig.snap ? t : lerp(c.value, t, damp(9, dt)); if (c.value < 0.004) c.value = 0; const on = c.value > 0;
    if (on !== !!G.roofed || (on && G.roofed !== model.body)) { G.roofed = on ? model.body : null; model.group.traverse((o) => { if (o.isMesh) { o.onBeforeRender = on ? keepEnv : THREE.Object3D.prototype.onBeforeRender; o.onAfterRender = on ? giveEnv : THREE.Object3D.prototype.onAfterRender; } }); }
    if (on) { land.road.projectNear(camera.position.x + origin.x, camera.position.z + origin.z, car.s, roofR); fx.cover = Math.abs(roofR.lat) < roofR.hw + 1 ? sat((roofR.roof || 0) * 3) : 0; } else fx.cover = 0;
  }
  const TV = new THREE.Vector3(), DRIVE = new Set(['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'KeyW', 'KeyA', 'KeyS', 'KeyD', 'Space']);
  function frame(dt) {
    const real = dt; if (G.slow > 0) { G.slow -= dt; dt *= lerp(1, 0.22, sat(G.slow / 0.35)); }   // a big hit plays out in slow motion
    const show = G.state === 'replay'; let run = (G.state === 'drive' || G.state === 'count' || G.state === 'title') && !G.frozen && !G.build; if (show) { const q = theatre.tick(real); run = q.run; dt = q.dt; acc = 0; } tape.on = G.state === 'drive';
    // --- buttons
    for (const k of input.take()) {
      if (show) { theatre.key(k); continue; }
      if (G.state === 'look') { if (k === 'Escape' || k === 'KeyP') { if (G.ended) $('look-new').click(); else $('look-back').click(); } else if (k === 'ArrowLeft' || k === 'ArrowRight') { parade.spin = 0; parade.to.a += k === 'ArrowLeft' ? -0.4 : 0.4; } else if (k === 'KeyV') $('look-replay').click(); continue; }
      if (G.state === 'title') { if (k === 'PadA' || (k === 'Enter' && document.activeElement === document.body)) begin(); continue; } if (G.state === 'pause') { if (k === 'PadA') pause(false); continue; }
      if (DRIVE.has(k) && rig.wreck && rig.wreck.t > 0.7) rig.wreck.out = true;
      if (k === 'KeyC') { const n = rig.next(); seat(n); hud.pop(n); if (inside.wanted) inside.load(); } else if (k === 'KeyV') watch(tape.length - 9); else if (k === 'KeyF') fx.lens.wipe(); else if (k === 'KeyR' && G.state === 'drive') recover(); else if (k === 'Escape' || k === 'KeyP') pause(true); else if (k === 'KeyM') { audio.mute(!audio.muted); save.put('sound', !audio.muted); $('o-sound').checked = !audio.muted; } else if (k === 'KeyE' || k === 'KeyQ') { if (!car.auto) car.shift(k === 'KeyE' ? 1 : -1); }   // only the menu turns automatic gears off: these keys are too easy to hit by accident
    }
    if (run && !show) {
      if (G.state === 'drive') { if (window.__drive) window.__drive(car, dt); else if (params.has('auto')) { car.auto = true; if (car.gear === 1) car.gear = 2; } else control(dt); if (G.over) { G.over += dt; car.input.throttle = 0; car.input.brake = 0.38; car.input.hand = 0; if (car.speed < 1.5 || G.over > 6) { timeUp(); } } }
      else if (G.state === 'count') { const i = input.poll(dt, 0); car.input.throttle = i.throttle; car.input.steer = i.steer; car.input.brake = 1; car.input.hand = 1; car.gear = 1; G.count -= dt; const n = Math.ceil(G.count / 0.86); if (n !== G.cn && n > 0 && n <= 3) { G.cn = n; hud.count(n); } if (G.count <= 0) { G.state = 'drive'; car.gear = 2; hud.count('Go'); { const w = wx.snowHere > 0.5; if (w || wx.now.night > 0.5) setTimeout(() => G.state === 'drive' && audio.say([w ? 'sn' : 'ni']), 700); } setTimeout(() => hud.count(''), 900); } }
      else { car.input.throttle = 0; car.input.brake = 1; car.input.steer = 0.35; car.input.hand = 1; }
      acc = Math.min(acc + dt, 0.12); while (acc >= STEP) { if (G.state === 'drive' && params.has('auto') && !window.__drive && !G.over) ai.drive(STEP); car.step(); if (G.state !== 'title') crash.step(STEP); if (tape.on) tape.step(); acc -= STEP; } if (tape.on) tape.noteDirt(cake, model.S);
    }
    if (!isFinite(car.pos.x + car.pos.y + car.vel.x + car.w.y)) { car.place(Math.max(START, G.lastS || START)); rig.snap = true; } G.lastS = car.s;
    if (G.build && (laid() || performance.now() - G.build > 9000)) { G.build = 0; fx.sim.reset(); G.fadeTo = 1; $('building').hidden = true; rig.snap = true; pipe.first = true; acc = 0; }
    // --- world follows the car
    land.road.ensure(car.s + 2600); jobs.setRange(Math.max(0, Math.floor(car.s) - 900), Math.floor(car.s) + 2600); G.low = Math.max(G.low || 0, Math.floor(car.s) - 900); if (car.s > 1500 && Math.floor(car.s / 200) !== G.trim) { G.trim = Math.floor(car.s / 200); land.road.trim(car.s - 900); }
    const k = acc / STEP; pose.pos.copy(car.prev.pos).lerp(TV.copy(car.pos), k); pose.q.copy(car.prev.q).slerp(q2.copy(car.q), k); pose.X.set(1, 0, 0).applyQuaternion(pose.q); pose.Y.set(0, 1, 0).applyQuaternion(pose.q); pose.Z.set(0, 0, 1).applyQuaternion(pose.q); model.update(car, pose, run ? dt : 1e-4);
    const ox = Math.round(car.pos.x / 4096) * 4096, oz = Math.round(car.pos.z / 4096) * 4096; if (ox !== origin.x || oz !== origin.z) pipe.first = true; origin.set(ox, 0, oz); root.position.copy(origin).negate(); U.uOrigin.value.copy(origin); if (G.placed !== land.tour || U.uPlace.value.x !== ox || G.placeZ !== oz) { G.placed = land.tour; G.placeZ = oz; setPlaces(land.tour, ox, oz); } U.uOrg.value.set(ox % 32768, oz % 32768); U.uFogHeight.value = lerp(U.uFogHeight.value || car.pos.y, car.pos.y, damp(1.5, dt)); U.uCarPos.value.copy(pose.pos).sub(origin); applyLook(run ? dt : 0); if (run) U.uTime.value += dt;
    if (G.state === 'look') parade.tick(real); jobs.tick(); terrain.update(pose.pos.x, pose.pos.z); road.update(car.s); props.update(car.s); sights.update(car.s, run ? dt : 0, wx.now.night); shelter(real); rig.update(G.state === 'pause' || G.frozen ? 0 : real, car, pose, origin); fx.hot = rig.tv && rig.wet ? 1 : 0; if (rig.cut) { pipe.first = true; fx.lens.clear(); if (mirror) mirror.full = true; } camera.updateMatrixWorld(); inside.frame(run ? dt : 0, car, wx, { km: G.dist / 1000, time: G.time, night: wx.now.night, lamps: lamps.on ? 1 : 0 }); if (inside.on !== G.inn) { G.inn = inside.on; $('dial').hidden = inside.on; } U.uEye.value.copy(camera.position); veg.update(camera.position.x + ox, camera.position.z + oz);
    birds.update(run ? dt : 0, car, origin, wx.now, wx.P, run && (G.state === 'drive' || show)); beasts.amount = tune.sights * 2; beasts.update(run ? dt : 0, car, origin, run && G.state === 'drive');
    // --- consequences
    crash.update(run ? dt : 0, origin); for (const h of crash.hits) { if (!show && h.power > 0.06 && h.kind !== 'glass' && h.kind !== 'part') box.note('hit', { what: h.kind, power: +h.power.toFixed(2), into: Math.round(h.v * 3.6), kmh: Math.round(car.speed * 3.6) }); if (h.power > 0.3) lamps.dead = 0.5; if (h.kind === 'flat') hud.pop('Puncture', `${keys.say('reset')} for a new tyre`); rig.bump(h.kind === 'glass' || h.kind === 'part' || h.kind === 'flat' ? 0.1 : 0.15 + h.power * 1.5); audio.hit(h); if (h.power > 0.2 && h.kind !== 'glass' && h.kind !== 'part') cake.knock(h.power, car, fx); input.rumble(h.power * 1.3 + 0.1, 0.3, 120 + 260 * h.power); if (!show && h.power > 0.25 && h.kind !== 'glass' && h.kind !== 'part') { G.hitAt = crash.clock; G.hitAt2 = G.time; pts.lose('crash'); if (G.slide) box.note('slide', { secs: +G.slide.t.toFixed(1), m: Math.round(G.slide.m), deg: G.slide.max, kmh: Math.round(G.slide.v * 3.6), links: G.slide.n, crashed: true }); G.slide = null; if (h.power > 0.34) { G.crashed = true; G.look = 1.4; if (!rig.wreck) G.slow = 0.7; } if (G.time - G.said > 4) { G.said = G.time; audio.say([crash.gone.bonnet && !G.bon ? 'c6' : h.power > 0.6 ? ['c5', 'c1', 'c4'][(Math.random() * 3) | 0] : ['c2', 'c3', 'c1'][(Math.random() * 3) | 0]], true); G.bon = crash.gone.bonnet; } } } crash.hits.length = 0;
    if (G.state === 'drive') {
      G.time += dt; if (G.last !== undefined && car.s > G.last) { G.dist += Math.min(car.s - G.last, 6); G.last = car.s; } else if (G.last === undefined) G.last = car.s; score(dt); insects(dt); G.stats.top = Math.max(G.stats.top, car.speed); pts.update(dt); if (pts.over && !G.over) G.over = 1e-3; hud.checks = props.checks;
      const say = notes.update(car.s, car.speed); if (say) audio.say(say, say.length > 0 && !(G.time - G.said < 1.5)); hud.notes(notes.list, car.s); { const b = notes.brake(car); if (b && !hud.brOn) G.brakes = (G.brakes || 0) + 1; hud.brake(b, G.brakes < 9 && !touch ? keys.say('brake') : ''); } hud.distance(G.dist, G.best); if (G.best > 400 && G.dist > G.best && !G.newBest) { G.newBest = true; hud.pop('New record'); audio.say(['best']); } if (G.dist > G.best && Math.floor(G.dist / 250) !== G.sv) { G.sv = Math.floor(G.dist / 250); save.put('best', Math.round(G.dist)); }
      const sv = Math.floor(car.s / SERVICE_EVERY); if (sv > (G.service || 0)) { G.service = sv; const hurt = car.damage.total > 0.02; crash.reset(); hud.pop(hurt ? 'Car repaired' : 'Service', `${sv * 2.5} km`); }
      // Once it has come to rest, go and look at the damage.
      if (G.look > 0) { G.look -= dt; if (car.speed < 5 && !rig.wreck && !VIEWS[rig.view].side && !inside.on) { rig.showWreck(openSide()); G.look = 0; if (!touch) { hud.hint(`Press ${keys.say('replay')} to watch that again`); G.hintT = 4.5; } } } if (rig.wreck && !rig.wreck.out && (car.speed > 8 || rig.wreck.t > 4.2)) rig.wreck.out = true;
      if (mode === 'arcade' && G.lost > 2.4 && !rig.wreck) recover(car.damage.total > 0.55, 'lost');
      // Wrong way up, wedged, or lost in the woods.
      const rd = car.roadTh ?? 0, along = car.vel.x * Math.sin(rd) + car.vel.z * Math.cos(rd); G.wrong = along < -4 && Math.abs(car.lat) < 14 ? (G.wrong || 0) + dt : 0; G.lost = Math.abs(car.lat || 0) > 13 ? (G.lost || 0) + dt : 0;
      const bad = car.Y.y < 0.35 || (car.speed < 1.2 && (car.input.throttle > 0.5) && G.time > 3) || Math.abs(car.lat || 0) > 60; G.stuck = bad && !(rig.wreck && rig.wreck.t < 2.2) ? G.stuck + dt : Math.max(0, G.stuck - dt * 2); G.hintT = (G.hintT || 0) - dt; if (G.stuck > 1.1) hud.hint(touch ? 'Tap here to get back on the road' : `Press ${keys.say('reset')} to get back on the road`); else if (G.wrong > 1.6) hud.hint(touch ? 'Wrong way. Tap here to turn round' : `Wrong way. Press ${keys.say('reset')} to turn round`); else if (G.lost > 1.2) hud.hint(`The road is ${Math.round(Math.abs(car.lat))} m away. ${touch ? 'Tap here' : `Press ${keys.say('reset')}`} to go back to it`); else if (car.damage.total > 0.75 && car.speed < 14) hud.hint(`Service in ${((SERVICE_EVERY - (car.s % SERVICE_EVERY)) / 1000).toFixed(1)} km, or press ${keys.say('reset')} for a new car`); else if (G.hintT < 0) hud.hint(''); hud.map(car, land, dt); if (G.stuck > 3.2) recover(car.damage.total > 0.55, 'stuck');
    }
    if (G.state !== 'title' && !show) hud.draw(car, dt); fx.update(run ? dt : 0, car, model, camera, origin, shadows); if (run && G.state !== 'title') { const fell = cake.update(dt, car, fx, fx.soil, wx.now, fx.mudCol); if (fell > 0.12 && audio.ready) audio.play('thud', 0.05 + 0.22 * fell, { rate: 1.35 + 0.4 * Math.random(), rev: 0.02 }); }
    // Overrun flames from the exhaust
    if (run && G.state !== 'title') { if (car.input.throttle < 0.2 && G.thr > 0.6 && car.rpm > car.spec.redline * 0) G.flame = car.rpm > car.spec.engine.redline * 0.62 ? 0.45 : 0; G.flame = Math.max(0, (G.flame || 0) - dt); if ((G.flame > 0 && Math.random() < dt * (carId === 'wrc' ? 24 : 11) * car.eng.torque) || (car.limiter > 0 && Math.random() < dt * 20)) { const e = model.exhaust, o = model.off, lx = e.x + o.x, ly = e.y + o.y, lz = e.z + o.z, p = { x: U.uCarPos.value.x + pose.X.x * lx + pose.Y.x * ly + pose.Z.x * lz, y: pose.pos.y + pose.X.y * lx + pose.Y.y * ly + pose.Z.y * lz, z: U.uCarPos.value.z + pose.X.z * lx + pose.Y.z * ly + pose.Z.z * lz }; fx.flame(p, { x: -pose.Z.x, z: -pose.Z.z }, car.vel, (carId === 'wrc' ? 1.3 : 0.9) * (0.6 + 0.4 * car.eng.torque)); } G.thr = lerp(G.thr || 0, car.input.throttle, damp(9, dt)); }
    // --- sound
    if (audio.ready && G.state !== 'pause') { const dx = U.uCarPos.value.x - camera.position.x, dz = U.uCarPos.value.z - camera.position.z, d = Math.hypot(dx, dz), side = rig.apart; TV.set(1, 0, 0).applyQuaternion(camera.quaternion); camO.pan = lerp(camO.pan, side ? clamp((dx * TV.x + dz * TV.z) / Math.max(d, 1), -1, 1) : clamp(-car.beta * 0.3, -0.4, 0.4), damp(8, dt)); camO.close = side && !rig.snap ? lerp(camO.close || 0, clamp(-(d - (camO.d ?? d)) / Math.max(dt, 1e-3), -50, 50), damp(12, dt)) : 0; camO.d = d; camO.dist = side ? Math.min(d, 12 + Math.max(0, d - 12) * (rig.tv ? 0.3 : 1)) : 7; camO.front = side ? sat(-(dx * pose.Z.x + dz * pose.Z.z) / Math.max(d, 1)) : 0; camO.view = rig.inside ? 'Cockpit' : rig.tv ? '' : VIEWS[rig.view].name; camO.cave = U.uCave.value; camO.wet = Math.min(1.4, U.uRain.value) * (1 - fx.cover); camO.snow = wx.snowHere; camO.night = wx.now.night > 0.5; camO.gust = U.uGust.value * (U.uRain.value + U.uFall.value > 0.02 ? 1 : lerp(0.35, 0.9, wx.P[3])); camO.P = wx.P; audio.update(dt, car, fx, camO); }
    if (run && G.state === 'drive') { const L = fx.level; input.rumble(sat(L.burst * 0.8), sat(car.maxSlip / 16) * 0.35 + sat(car.speed / 40) * 0.12, 80); }
    box.frame(real); car.events.length = 0; tape._ne = 0; ahead.set(0, 0, -1).applyQuaternion(camera.quaternion).setY(0).normalize(); shadows.update(U.uCarPos.value, ahead); veg.arrange(camera, U.uCarPos.value, shadows.dir, origin.x, origin.z, shadows); wind.update(run ? dt : 0, car, camera, origin, wx, shadows); pipe.glare = G.glare === false || !Q.reflect ? 0 : (1 - wx.now.night) * (1 - sat((wx.now.rain + wx.now.fall3) * 3)) * sat(wx.now.power / 3); { const b = car.input.brake; if (G.state === 'look') car.input.brake = 0; lamps.update(G.state === 'look' ? 0.05 : dt, car, pose, origin, car.spec, model); car.input.brake = b; } if ((G.state === 'title' || G.state === 'look') && wx.now.night > 0.5) { const t = lamps.tail; t.color.setRGB(1, 0.88, 0.74); t.intensity = 30; t.position.copy(camera.position).lerp(U.uCarPos.value, 0.42); t.position.y += 1.5; G.lit = true; } else if (rig.tv && wx.now.night > 0.5 && ['track', 'low', 'water', 'side', 'orbit', 'crane'].includes(rig.tv.as)) { const t = lamps.tail, c = U.uCarPos.value, d = Math.max(1, camera.position.distanceTo(c)), k = Math.min(3.6, d * 0.7) / d; t.color.setRGB(1, 0.84, 0.70); t.intensity = 17 * wx.now.night; t.position.copy(c).addScaledVector(TV.copy(camera.position).sub(c), k); t.position.y = c.y + 2.3; G.lit = true; } else if (G.lit) { G.lit = false; lamps.tail.color.setHex(0xff1408); }    /* a torch on the car while you choose */ storm.update(run ? dt : 0, wx.now, fx.E);
    camera.updateMatrixWorld(); pipe.dazzle.on = G.glare !== false && Q.sim !== 'low'; pipe.dazzle.update(model, camera, pose, wx.now.lamp, lamps.on ? lamps.k : 1 - 0.4 * car.damage.total);
    const f = G.fade; G.fade = clamp(f + Math.sign(G.fadeTo - f) * real * (G.fadeTo ? 2.6 : 5), 0, 1); if (G.fade === 0 && G.after && !G.build) { const a = G.after; G.after = null; a(); G.fadeTo = 1; } pipe.mGrade.uniforms.uFade.value = G.fade;
    { const L = fx.lens, side = !rig.wet; pipe.mGrade.uniforms.uBlade.value.copy(L.u.uBlade); if (side) pipe.mGrade.uniforms.uBlade.value.y = 0; for (const e of L.events) if (audio.ready && !side && G.state !== 'title') audio.wiper(e === 'turn' ? 1 : 0, L.water + Math.min(1, U.uRain.value) * 0.5); L.events.length = 0; if (G.state === 'drive' && !L.auto && L.mess > 0.9 && !G.wipeHint) { G.wipeHint = true; hud.hint(touch ? 'Tap Wipe to clear the camera' : `Press ${keys.say('wipe')} to wipe the camera`); G.hintT = 5; } }
    { const S = model.S; S.uBeads.value = lerp(S.uBeads.value, sat(Math.min(1, U.uRain.value) * 1.1 + fx.level.water * 0.8), damp(U.uRain.value > 0.03 || fx.level.water > 0.1 ? 0.9 : 0.12, dt)); S.uBeadT.value = (S.uBeadT.value + dt * (0.7 + car.speed * 0.06)) % 4096; if (mirror && (mirror.full || shadows.fine || shadows.frame & 1)) mirror.update(U.uCarPos.value, model.group, S); }     // every other frame, when the wider shadow map rests
    const cine = rig.tv ? (rig.tv.k ? { z: rig.tv.fz, k: rig.tv.k, sq: rig.tv.sq, blades: rig.tv.blades } : null) : rig.orbit || rig.wreck || VIEWS[rig.view].side ? { z: camera.position.distanceTo(U.uCarPos.value), k: rig.orbit ? 15 : rig.wreck ? 13 : 9 } : null;
    // A paused replay keeps adding pictures of the same moment until it is as clean as a photograph.
    let accum = window.__accum || null; if (G.state === 'look' && plain && !G.build) { G.still = parade.moving || pipe.W !== G.stillW ? 0 : Math.min((G.still || 0) + 1, 200); G.stillW = pipe.W; if (!parade.moving) accum = { i: G.still, still: true }; } else if (show && !run && plain && !G.build) { G.still = rig.cut || G.stillT !== theatre.t || pipe.W !== G.stillW ? 0 : Math.min((G.still || 0) + 1, 200); G.stillT = theatre.t; G.stillW = pipe.W; accum = { i: G.still, still: true }; } if (accum) { const h = (i, b) => { let f = 1, r = 0; while (i > 0) { f /= b; r += f * (i % b); i = Math.floor(i / b); } return r; }, w = pipe.W, v = pipe.H, j = accum.n0 ? accum.n0 + accum.i : accum.i; camera.setViewOffset(w, v, (h(j + 1, 2) - 0.5) * 0.9, (h(j + 1, 3) - 0.5) * 0.9, w, v); } else if (camera.view && camera.view.enabled) camera.clearViewOffset();
    cm.compose(U.uCarPos.value, pose.q, one); if (pipe.first) cmp.copy(cm); pipe.render({ scene, camera, fx: fx.p.scene, overlay: rig.wet && !inside.on ? fx.overlay : null, inside: inside.through, shadows, head: lamps.head, dt: Math.max(real, 1e-3), carMatrix: cm, carMatrixPrev: cmp, focus: cine, accum, planeY: Q.reflect ? waterline() - origin.y : null }); cmp.copy(cm);
    if (parade.photo && G.state === 'look') { parade.photo = false; canvas.toBlob((b) => { if (!b) return; const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = `gravel-rally-${(G.dist / 1000).toFixed(1)}km.png`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 9000); }, 'image/png'); }
  }

  // Which sheet of water the mirror belongs to: the biggest one in view, and the road ahead when there is none.
  let pool = null; const eyeW = new THREE.Vector3(), poolW = {};
  function waterline() {
    const road = land.road, far = rig.tv ? 90 : 45; let best = 0, pick = null, held = 0; eyeW.copy(camera.position).add(origin); camera.getWorldDirection(TV);
    for (const p of road.puddles) {
      if (Math.abs(p.s - car.s) > 130 || p.rs * p.rl < 2) continue; const c = road.sample(p.s, poolW), dx = c.x + Math.cos(c.th) * p.lat - eyeW.x, dz = c.z - Math.sin(c.th) * p.lat - eyeW.z, d = Math.max(0.5, Math.hypot(dx, dz) - p.rs);
      if (d > far || (d > 2 && dx * TV.x + dz * TV.z < 0)) continue; const v = (p.rs * p.rl) / (d * d + 6); if (p === pool) held = v; if (v > best) { best = v; pick = p; }
    }
    if (!pool || rig.cut || held <= 0 || best > held * 1.6) { pool = pick; held = best; }
    if (!pool || held < 0.02) for (const g of road.sights) { // nothing close by: a lake, or the water under a bridge
      if (g.type === 'lake' ? g.b < car.s - 60 || g.a > car.s + 170 || g.lake.level === undefined : g.type !== 'bridge' || Math.abs(g.s - car.s) > 60) continue; pool = null; return g.type === 'lake' ? g.lake.level : road.pt(g.s).y - g.deep + 0.62;
    }
    return pool ? pool.level + U.uFlood.value : road.pt(car.s + 12).y;
  }

  // ---- keep it smooth: lower the resolution before the frame rate ------------------------------------
  const perf = { t: 0, n: 0, good: 0, bad: 0, avg: 0 };
  function adapt(dt) { if (dt > 0.09 || document.hidden) return; perf.t += dt; perf.n++; if (perf.t < 1.2) return; const a = perf.avg = perf.t / perf.n; perf.t = perf.n = 0; if (plain) { if (a > 1 / 22 && pipe.scale > 0.7) { pipe.scale *= 0.85; pipe.setSize(pipe.w, pipe.h); } return; } if (setting !== 'auto' || G.state === 'wait') return; let s = pipe.scale; if (a > 1 / 50) { perf.good = 0; s = Math.max(0.5, s * (a > 1 / 35 ? 0.8 : 0.9)); if (s <= 0.66 && veg.q.grass > 0.35) { veg.q.grass *= 0.6; veg.q.grassR = Math.max(34, veg.q.grassR * 0.8); } if (s <= 0.55 && Q.msaa) { Q.msaa = 0; pipe.W = 0; } if (s <= 0.55 && Q.reflect) Q.reflect = false; if (s <= 0.5 && a > 1 / 38 && ++perf.bad > 4) save.put('auto_gfx', 'low'); /* start simpler next time */ } else if (a < 1 / 58 && ++perf.good > 6) { perf.good = 0; s = Math.min(1, s * 1.08); } if (Math.abs(s - pipe.scale) > 0.02) { pipe.scale = s; pipe.setSize(pipe.w, pipe.h); } }
  function loop() { requestAnimationFrame(loop); const n = performance.now(), dt = Math.min(0.1, Math.max(0.0005, (n - last) / 1000)); last = n; if (window.__manual) return; frame(dt); if (!document.body.classList.contains('loading')) adapt(dt); }

  // ---- menu wiring -----------------------------------------------------------------------------------
  if (params.get('view')) save.d.cam = { cockpit: 'Cockpit', chase: 'Chase', bonnet: 'Bonnet' }[params.get('view')] || save.d.cam; seat(VIEWS[viewOf()].name); for (const r of document.querySelectorAll('input[name=from]')) r.onchange = () => { save.put('cam', r.value === 'in' ? 'Cockpit' : 'Chase'); if (r.value === 'in') { const v = rig.view; rig.view = viewOf(); inside.load(); rig.view = v; } };
  let mode = MODES[params.get('mode')] ? params.get('mode') : MODES[save.d.mode] ? save.d.mode : save.d.help === false ? 'real' : 'rally'; const chooseMode = (k) => { mode = k; car.setMode(k); $('modetxt').textContent = MODETXT[k]; $('mode-' + k).checked = true; showLevel(); showEngine(); };
  // Real comes with the engine the car was built with, the others with a better one, until you say otherwise.
  let engine = ENGINES[params.get('engine')] ? params.get('engine') : ENGINES[save.d.engine] ? save.d.engine : ''; const engineNow = () => engine || (mode === 'real' ? 'stock' : 'tuned'), showEngine = () => { const k = engineNow(); car.setEngine(k); $('engine-' + k).checked = true; $('enginetxt').textContent = `${Math.round(car.spec.hp * ENGINES[k].torque / 10) * 10} hp`; }; for (const r of document.querySelectorAll('input[name=engine]')) r.onchange = () => { engine = r.value; save.put('engine', engine); showEngine(); };
  // Points are counted either way; the clock is up to you.
  const RUNTXT = () => { const b = pts.bestScore; $('runtxt').textContent = b ? `best ${b.toLocaleString('en-US')} in ${MODES[mode].name}` : ''; }; pts.clock = params.get('run') ? params.get('run') !== 'free' : save.d.run !== 'free'; $(pts.clock ? 'run-clock' : 'run-free').checked = true;
  for (const r of document.querySelectorAll('input[name=run]')) r.onchange = () => { pts.clock = r.value === 'clock'; save.put('run', r.value); RUNTXT(); };
  let level = LEVELS[params.get('level')] ? params.get('level') : LEVELS[save.d.level] ? save.d.level : 'medium'; const showLevel = () => { const real = mode === 'real'; car.setLevel(level); $('level-' + level).checked = true; $('leveltxt').textContent = real ? 'Real is always hard' : LEVELTXT[level]; for (const r of document.querySelectorAll('input[name=level]')) r.disabled = real; };
  for (const r of document.querySelectorAll('input[name=level]')) r.onchange = () => { level = r.value; showLevel(); save.put('level', level); }; chooseMode(mode); RUNTXT(); for (const r of document.querySelectorAll('input[name=mode]')) r.onchange = () => { chooseMode(r.value); save.put('mode', r.value); RUNTXT(); };
  $('place-' + place).checked = true; for (const r of document.querySelectorAll('input[name=place]')) r.onchange = () => { choosePlace(r.value); showTune(); };
  $('car-' + carId).checked = true; $('time-' + time).checked = true; for (const r of document.querySelectorAll('input[name=car]')) r.onchange = () => chooseCar(r.value); for (const r of document.querySelectorAll('input[name=time]')) r.onchange = () => chooseSky(r.value, weather); for (const r of document.querySelectorAll('input[name=weather]')) r.onchange = () => { chooseSky(time, r.value); showTune(); };
  /** Weather that makes no sense where the run begins cannot be picked; what was picked comes back with a place where it does. */
  const NOT = { snow: 'It does not snow in the desert', rain: 'Too cold for rain up here' }, startP = () => Object.keys(PLACES).map((k) => (k === place ? 1 : 0));
  const showTune = () => { const here = wx.fit(weather, startP()); for (const k in NOT) { const e = $('weather-' + k), off = wx.fit(k, startP()) !== k; e.disabled = off; e.parentElement.title = off ? NOT[k] : ''; } $('weather-' + here).checked = true;
    for (const k in WORDS) { $('r-' + k).value = Math.round(tune[k] * 100); $('v-' + k).textContent = (k === 'heavy' && here === 'snow' ? SNOWY : WORDS[k])[Math.max(tune[k] >= 0.05 && WORDS[k][0] === 'None' ? 1 : 0, Math.min(4, Math.floor(tune[k] * 4.99)))]; } $('heavy').hidden = here === 'dry' && tune.change < 0.05; $('trips').textContent = [tune.tour < 0.05 ? '' : 'new places', tune.change < 0.05 ? '' : 'new weather'].filter(Boolean).join(', ') || 'stays the same'; let name = 'Your mix'; for (const b of document.querySelectorAll('#presets button')) { const P = PRESETS[b.dataset.p], on = Object.keys(P).every((k) => Math.abs(P[k] - tune[k]) < 0.026); b.setAttribute('aria-pressed', on); if (on) name = b.textContent; } $('wild').textContent = name; };
  const tuned = (done) => { showTune(); applyTune(); if (!done) return; save.put('tune', { ...tune }); if (G.state === 'title' && roadChanged()) { rebuild(); titleShot(); } };
  for (const k in WORDS) { $('r-' + k).oninput = (e) => { tune[k] = e.target.value / 100; tuned(false); }; $('r-' + k).onchange = () => tuned(true); } for (const b of document.querySelectorAll('#presets button')) b.onclick = () => { Object.assign(tune, PRESETS[b.dataset.p]); tuned(true); }; showTune();
  const tell = () => { for (const k of ['hand', 'camera', 'wipe', 'reset']) $('h-' + k).textContent = keys.say(k); $('h-drive').textContent = keys.driving; { const g = (a) => keys.name(keys.map[a].find((c) => c)) || 'no key set'; $('h-gears').textContent = `turn off to shift yourself: ${g('up')} up, ${g('down')} down`; } $('h-wipe2').textContent = `or press ${keys.say('wipe')}`; }; keys.onchange = tell; tell(); $('m-keys').onclick = $('p-keys').onclick = () => keys.open(); $('m-keys').hidden = touch;
  for (const [id, k] of [['tv-cam', 'tvcam'], ['tv-slow', 'tvslow']]) { const e = $(id); if (save.d[k] && [...e.options].some((o) => o.value === save.d[k])) e.value = save.d[k]; e.addEventListener('change', () => save.put(k, e.value)); }
  $('go').onclick = begin; $('pick').addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.matches('input[type=radio]')) begin(); }); $('p-go').onclick = () => pause(false); $('p-replay').onclick = () => watch(); if (guess === 'med' || guess === 'low') $('tv-cine').checked = false; if (save.d.cine !== undefined) $('tv-cine').checked = save.d.cine; $('tv-cine').addEventListener('change', (e) => save.put('cine', e.target.checked)); $('p-menu').onclick = finish; $('pause').addEventListener('cancel', (e) => { e.preventDefault(); pause(false); }); $('pause').addEventListener('close', () => { if (G.state === 'pause') pause(false); });      // some browsers close it without asking
  const opt = (id, key, on, init) => { const e = $(id); e.checked = init; on(init); e.onchange = () => { save.put(key, e.checked); on(e.checked); }; }; opt('o-sound', 'sound', (v) => audio.mute(!v), save.d.sound !== false); opt('o-map', 'map', (v) => { $('map').hidden = !v; }, save.d.map !== false); opt('o-glare', 'glare', (v) => { G.glare = v; }, save.d.glare !== false); opt('o-wipe', 'wipe', (v) => { fx.lens.auto = v; }, save.d.wipe !== false); opt('o-voice', 'voice', (v) => { audio.voiceOn = v; }, save.d.voice !== false); opt('o-box', 'box', (v) => box.want(v), save.d.box !== false); opt('o-auto', 'autogears', (v) => { car.auto = v; if (v && car.gear === 1 && G.state !== 'count') car.gear = 2; }, save.d.autogears !== false); $('o-gfx').value = setting; $('o-gfx').onchange = (e) => { save.put('gfx', e.target.value); location.reload(); };
  const T = input.touch; for (const [id, k] of [['t-l', 'l'], ['t-r', 'r'], ['t-g', 't'], ['t-b', 'b'], ['t-h', 'h']]) { const b = $(id); b.addEventListener('pointerdown', (e) => { T[k] = 1; b.setPointerCapture(e.pointerId); e.preventDefault(); }); for (const ev of ['pointerup', 'pointercancel', 'lostpointercapture']) b.addEventListener(ev, () => { T[k] = 0; }); } $('t-c').onclick = () => input.pressed.push('KeyC'); $('t-w').onclick = () => input.pressed.push('KeyF'); $('t-p').onclick = () => pause(true); $('hint').onclick = () => input.pressed.push('KeyR'); if (touch) $('hint').style.pointerEvents = 'auto';
  addEventListener('resize', size); document.addEventListener('visibilitychange', () => { if (document.hidden) { if (G.state === 'replay') { if (theatre.playing) theatre.toggle(); } else pause(true); keepBest(); } last = performance.now(); }); addEventListener('pagehide', keepBest); canvas.addEventListener('webglcontextlost', (e) => { e.preventDefault(); document.body.classList.add('loading'); fail('The graphics driver reset. Reload the page to carry on.'); });

  RUNTXT_ = RUNTXT; pts.reset();
  window.__g = { pts, again, sights, beasts, get mirror() { return mirror; }, box, inside, G, newRun, score, worldOpts, car, model, land, rig, pipe, terrain, road, veg, props, crash, fx, audio, notes, input, keys, parade, lookAt, finish, hud, shadows, sky, jobs, U, frame, renderer, scene, camera, ai, begin, recover, perf, chooseCar, chooseSky, chooseMode, rebuild, tune, applyTune, lamps, storm, cake, birds, wind, get mirror() { return mirror; }, tape, theatre, watch, cinema, travel, laid, wx, choosePlace, get cond() { return wx.now; }, get building() { return !!G.build; }, get ready() { return terrain.complete && veg.complete && road.ready > 10 && jobs.backlog === 0; }, get paused() { return G.frozen; }, set paused(v) { G.frozen = v; } };
  size(); titleShot(); rig.snap = true; loop();
  // The headlamps change every lit shader: build those versions now, not at nightfall.
  const warmUp = async () => { const h = lamps.head, l = lamps.tail, v = [h.visible, l.visible]; for (const on of [!v[0], v[0]]) { h.visible = l.visible = on; const p = renderer.compileAsync(scene, camera); h.visible = v[0]; l.visible = v[1]; await p; } await renderer.compileAsync(fx.p.scene, camera); await pipe.warm(); };
  const t0 = performance.now(), go = () => { document.body.classList.remove('loading'); audio.prepare(); $('go').focus({ preventScroll: true }); pipe.first = true; if (params.has('auto')) begin(); };
  const wait = setInterval(() => { if (!window.__g.ready && performance.now() - t0 < 14000) return; clearInterval(wait); Promise.race([warmUp().catch(() => {}), new Promise((r) => setTimeout(r, 6000))]).then(go); }, 120);
}
boot().catch((e) => { console.error(e); fail('Something went wrong while loading: ' + e.message); });
