// Build with the matching afterimage sources from jorgeper/the-raft.
// Three.js owns the camera, meshes, particle projection and glass shading.
#include "render.c"
#include "score.c"
void prepare(void){init_render();}
void music(void){compose();}
void *samples(void){return pcm;}
void *heights(void){return land;}
void *albedo(void){return rock;}
void *skymap(void){return sky;}
void *galaxy(void){return stars;}
void *flow(float t){
 int wanted=(int)(30*t)+28;
 if(wanted<fluid_tick){memset(fluid,0,sizeof(fluid));memset(pressure,0,sizeof(pressure));fluid_tick=0;}
 while(fluid_tick<wanted){ink_step(fluid_tick/30.f);fluid_tick++;}
 return fluid[0];
}
