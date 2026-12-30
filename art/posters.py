import sys,time;sys.path.insert(0,'.')
from scene import *
BG=dict(drip=lambda:(curtain(['#1262cc','#3390ea','#62b4fb']),cyc(['#3390ea','#5cb0fa'],.1,depth=6)),
 pill=lambda:cyc(['#2f3fd6','#5b6dff'],.25,60),bell=lambda:cyc(['#ff6a2c','#ff9a4f'],.25,60),badge=lambda:cyc(['#10142b','#232a52'],.5,45,rough=.45),glove=lambda:cyc(['#f0426a','#ff7f8f'],.25,60),plaster=lambda:cyc(['#8d74f0','#b8a2ff'],.25,60))
POS=dict(drip=((.55,0,.15),(0,0,-6),.98),pill=((.6,0,.12),(0,17,-12),1.02),bell=((.35,0,0),(0,-7,10),1.02),badge=((.55,0,.2),(4,7,-14),1.0),glove=((.45,0,0),(0,8,-10),1.02),plaster=((.6,0,0),(0,-9,16),.98))
def poster(n,px,spp,out):
    reset();CAST[n]();group(None,*POS[n]);BG[n]();dk=n in('badge',)
    stage((0,-12,2.5),(0,0,1.92),72,wd=.32 if not dk else .22,key=620,rim=520,rimc={'drip':'#ff9bd0','pill':'#ff8a5e','bell':'#ffd0f0','badge':'#8f7bff','glove':'#ffd28a','plaster':'#ffb48a'}[n]);render(out,px,px,spp)
def hero(w,h,spp,out):
    reset()
    P=dict(drip=((-1.3,.6,.55),(0,3,5),.86),badge=((5.2,.7,1.35),(4,-6,-10),.8),pill=((.5,-1.0,.05),(0,14,-8),.84),bell=((2.3,-.1,0),(0,-5,6),.93),glove=((3.75,-2.0,0),(0,6,-12),.66),plaster=((-2.95,-1.7,0),(0,-10,15),.72))
    for n in P:CAST[n]();group(None,*P[n])
    curtain(['#1262cc','#3390ea','#62b4fb'],y=3,w=30,h=11);cyc(['#3390ea','#5cb0fa'],.1,depth=9)
    stage((0,-16,2.9),(0,0,2.3),46,wd=.36,key=1250,rim=850);render(out,w,h,spp)
if __name__=='__main__':
    a=sys.argv[1]
    for n in sys.argv[2:]:
        t=time.time()
        if a=='t':
            hero(960,480,16,'./p_hero.png') if n=='hero' else poster(n,360,20,f'./p_{n}.png')
        else:
            hero(2000,1000,64,'./f_hero.png') if n=='hero' else poster(n,840,64,f'./f_{n}.png')
        print(n,round(time.time()-t),flush=True)
