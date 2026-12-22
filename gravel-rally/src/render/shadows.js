// Sun shadows in three nested maps centred on the action: crisp around the car, soft in the distance.
import * as THREE from 'three';
import { U } from './shared.js';

const base = THREE.ShaderChunk.lights_fragment_begin;
const start = base.indexOf('#if ( NUM_DIR_LIGHTS > 0 ) && defined( RE_Direct )');
const end = base.indexOf('#if ( NUM_RECT_AREA_LIGHTS > 0 )');
THREE.ShaderChunk.lights_fragment_begin = base.slice(0, start) + /* glsl */`
#if ( NUM_DIR_LIGHTS > 0 ) && defined( RE_Direct )
{
  // All directional lights are cascades of one sun; the first carries its colour.
  DirectionalLight directionalLight = directionalLights[ 0 ];
  getDirectionalLightInfo( directionalLight, directLight );
  float sunShade = 1.0;
  #if defined( USE_SHADOWMAP ) && NUM_DIR_LIGHT_SHADOWS > 2
    if ( receiveShadow ) sunShade = cascadeShadow();
    if ( directionalLights[ 1 ].color.b > 0.01 ) sunShade *= 1.0 - directionalLights[ 1 ].color.b * cloudShade( ( cameraPosition - vViewPosition * mat3( viewMatrix ) ).xz * 0.0052 + directionalLights[ 1 ].color.rg );
  #endif
  #ifdef SUN_OCCLUSION
    sunShade *= SUN_OCCLUSION;
  #endif
  vec3 sunRaw = directLight.color;
  directLight.color *= sunShade;
  RE_Direct( directLight, geometryPosition, geometryNormal, geometryViewDir, geometryClearcoatNormal, material, reflectedLight );
  #ifdef TRANSLUCENT
    // Light coming through leaves and needles from behind.
    float tl = pow( saturate( dot( -geometryViewDir, directLight.direction ) ), 3.0 ) * 1.2 + 0.28;
    float wrap = saturate( 0.55 - dot( geometryNormal, directLight.direction ) );
    reflectedLight.directDiffuse += directLight.color * diffuseColor.rgb * vec3( 1.05, 1.1, 0.55 ) * tl * wrap * TRANSLUCENT * RECIPROCAL_PI;
  #endif
}
#endif
` + base.slice(end);

THREE.ShaderChunk.shadowmap_pars_fragment = THREE.ShaderChunk.shadowmap_pars_fragment + /* glsl */`
#if defined( USE_SHADOWMAP ) && NUM_DIR_LIGHT_SHADOWS > 2 && defined( SHADOWMAP_TYPE_PCF )
  // The shadows of passing clouds. Where they are and how dark comes in the colour of the second, unlit cascade light.
  float cldH( vec2 p ) { vec3 q = fract( vec3( p.xyx ) * 0.1031 ); q += dot( q, q.yzx + 33.33 ); return fract( ( q.x + q.y ) * q.z ); }
  float cldN( vec2 p ) { vec2 i = floor( p ), f = fract( p ); f = f * f * ( 3.0 - 2.0 * f ); return mix( mix( cldH( i ), cldH( i + vec2( 1, 0 ) ), f.x ), mix( cldH( i + vec2( 0, 1 ) ), cldH( i + vec2( 1, 1 ) ), f.x ), f.y ); }
  float cloudShade( vec2 p ) { return smoothstep( 0.53, 0.70, cldN( p ) * 0.62 + cldN( p * 2.7 + 5.0 ) * 0.27 + cldN( p * 7.0 ) * 0.11 ); }
  float cascadeEdge( vec4 c ) { vec2 q = abs( c.xy / c.w * 2.0 - 1.0 ); return max( q.x, q.y ); }
  float cascadeTap( const int i ) { return 1.0; }
  #define CASC( I ) getShadow( directionalShadowMap[ I ], directionalLightShadows[ I ].shadowMapSize, 1.0, directionalLightShadows[ I ].shadowBias, directionalLightShadows[ I ].shadowRadius, vDirectionalShadowCoord[ I ] )
  float cascadeShadow() {
    float e0 = cascadeEdge( vDirectionalShadowCoord[ 0 ] ), e1 = cascadeEdge( vDirectionalShadowCoord[ 1 ] ), e2 = cascadeEdge( vDirectionalShadowCoord[ 2 ] );
    float d = interleavedGradientNoise( gl_FragCoord.xy + 13.7 ) * 0.12;
    if ( e0 + d < 0.98 ) return CASC( 0 );
    if ( e1 + d < 0.98 ) return CASC( 1 );
    if ( e2 < 1.0 ) return mix( CASC( 2 ), 1.0, smoothstep( 0.85, 1.0, e2 ) );
    return 1.0;
  }
#endif
`;

export class SunShadows {
  constructor(scene, quality) {
    const sizes = quality.shadow;
    this.half = [15, 70, 420];
    this.lights = this.half.map((h, i) => {
      const l = new THREE.DirectionalLight(0xffffff, i ? 1e-6 : 1);
      l.castShadow = true;
      l.shadow.mapSize.setScalar(sizes[i]);
      const c = l.shadow.camera;
      c.left = c.bottom = -h; c.right = c.top = h; c.near = 1; c.far = i === 2 ? 1400 : 500;
      l.shadow.bias = [-0.00018, -0.0004, -0.0011][i];
      l.shadow.normalBias = [0.012, 0.05, 0.3][i];
      l.shadow.radius = [2.2, 1.7, 1.2][i];
      l.shadow.autoUpdate = false;
      scene.add(l, l.target);
      return l;
    });
    this.frame = 0;
    this._m = new THREE.Matrix4(); this._inv = new THREE.Matrix4(); this._v = new THREE.Vector3();
  }
  setSun(dir, color, intensity, jump = true) {
    this.dir = dir.clone().normalize();
    this.lights[0].color.copy(color); this.lights[0].intensity = intensity;
    this._m.lookAt(this.dir, new THREE.Vector3(), new THREE.Vector3(0, 1, 0)); this._inv.copy(this._m).invert();
    if (jump) this.force = true;
  }
  update(focus, ahead) {
    { const c = U.uCloud.value, l = this.lights[1]; l.intensity = 1; l.color.r = c.x; l.color.g = c.y; l.color.b = c.z; }
    this.frame++;
    for (let i = 0; i < 3; i++) {
      const every = this.fine ? [1, 1, 2][i] : [1, 2, 6][i];
      if (!this.force && this.frame % every !== (i === 2 ? 1 : 0)) continue;
      const l = this.lights[i], h = this.half[i], tex = (2 * h) / l.shadow.mapSize.x;
      const v = this._v.copy(focus).addScaledVector(ahead, [4, h * 0.62, h * 0.7][i]);
      v.applyMatrix4(this._inv); v.x = Math.round(v.x / tex) * tex; v.y = Math.round(v.y / tex) * tex; v.applyMatrix4(this._m);
      l.target.position.copy(v); l.position.copy(v).addScaledVector(this.dir, i === 2 ? 700 : 250);
      l.shadow.needsUpdate = true;
    }
    this.force = false;
  }
}
