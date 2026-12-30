from PIL import Image;import numpy as np,os
R=np.random.default_rng(3)
for n in 'drip pill bell badge hero'.split():
    p=f'./f_{n}.png'
    if not os.path.exists(p):print('缺',n);continue
    a=np.asarray(Image.open(p).convert('RGB')).astype(float);g=R.normal(0,1,a.shape[:2]);lum=a.mean(2)/255
    a+=(g*(4.2+3*(1-abs(2*lum-1))))[...,None];im=Image.fromarray(a.clip(0,255).astype('uint8'));im.save(f'../img/{n}.webp',quality=80,method=6);print(n,im.size,os.path.getsize(f'../img/{n}.webp')//1024,'KB')
