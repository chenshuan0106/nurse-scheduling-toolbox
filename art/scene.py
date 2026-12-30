import bpy,bmesh,math,sys,random
from mathutils import Vector,Matrix,Euler
from mathutils.bvhtree import BVHTree
def reset():
    bpy.ops.wm.read_factory_settings(use_empty=True)
def hexc(h,a=1):
    h=h.lstrip('#');c=[int(h[i:i+2],16)/255 for i in(0,2,4)];return tuple((x/12.92 if x<=.04045 else((x+.055)/1.055)**2.4) for x in c)+(a,)
def mat(cols,rough=.32,coat=.45,sss=.12,trans=0,emit=0,rim='#f3c6ff',rimf=.5,axis=(.35,0,1),noise=.18,metal=0,steps=None,scale=.42,cz=1.5):
    m=bpy.data.materials.new('m');m.use_nodes=True;n=m.node_tree.nodes;l=m.node_tree.links;b=next(x for x in n if x.type=='BSDF_PRINCIPLED')
    b.inputs['Roughness'].default_value=rough;b.inputs['Coat Weight'].default_value=coat;b.inputs['Coat Roughness'].default_value=.12;b.inputs['Subsurface Weight'].default_value=sss;b.inputs['Subsurface Scale'].default_value=.25;b.inputs['Transmission Weight'].default_value=trans;b.inputs['Metallic'].default_value=metal
    if isinstance(cols,str):cols=[cols]
    if len(cols)==1 and not rimf:b.inputs['Base Color'].default_value=hexc(cols[0]);
    else:
        t=n.new('ShaderNodeTexCoord');no=n.new('ShaderNodeTexNoise');no.inputs['Scale'].default_value=1.1;l.new(t.outputs['Object'],no.inputs['Vector'])
        d=n.new('ShaderNodeVectorMath');d.operation='DOT_PRODUCT';d.inputs[1].default_value=axis;l.new(t.outputs['Object'],d.inputs[0])
        a=n.new('ShaderNodeMath');a.operation='MULTIPLY_ADD';a.inputs[1].default_value=scale;a.inputs[2].default_value=.5-noise/2-scale*axis[2]*cz;l.new(d.outputs['Value'],a.inputs[0])
        a2=n.new('ShaderNodeMath');a2.operation='MULTIPLY_ADD';a2.inputs[1].default_value=noise;l.new(no.outputs[0],a2.inputs[0]);l.new(a.outputs[0],a2.inputs[2])
        r=n.new('ShaderNodeValToRGB');e=r.color_ramp.elements
        ps=steps or [i/(max(1,len(cols)-1)) for i in range(len(cols))]
        e[0].position=ps[0];e[0].color=hexc(cols[0]);e[1].position=ps[-1];e[1].color=hexc(cols[-1])
        for p,c in list(zip(ps,cols))[1:-1]:e.new(p).color=hexc(c)
        l.new(a2.outputs[0],r.inputs[0]);src=r.outputs[0]
        if rimf:
            lw=n.new('ShaderNodeLayerWeight');lw.inputs['Blend'].default_value=.35;mx=n.new('ShaderNodeMix');mx.data_type='RGBA'
            mu=n.new('ShaderNodeMath');mu.operation='MULTIPLY';mu.inputs[1].default_value=rimf;l.new(lw.outputs['Facing'],mu.inputs[0]);l.new(mu.outputs[0],mx.inputs[0]);l.new(src,mx.inputs[6]);mx.inputs[7].default_value=hexc(rim);src=mx.outputs[2]
        l.new(src,b.inputs['Base Color'])
        if emit:l.new(src,b.inputs['Emission Color'])
    if emit:
        b.inputs['Emission Strength'].default_value=emit
        if len(cols)==1:b.inputs['Emission Color'].default_value=hexc(cols[0])
    return m
def add(name,verts,faces,m,smooth=True,mods=()):
    me=bpy.data.meshes.new(name);me.from_pydata(verts,[],faces);me.update()
    bm=bmesh.new();bm.from_mesh(me);bmesh.ops.recalc_face_normals(bm,faces=bm.faces);bm.to_mesh(me);bm.free()
    o=bpy.data.objects.new(name,me);bpy.context.collection.objects.link(o);me.materials.append(m)
    if smooth:
        for p in me.polygons:p.use_smooth=True
    return o
def lathe(prof,m,seg=72,name='l'):
    V=[];F=[];k=len(prof)
    for i in range(seg):
        a=2*math.pi*i/seg
        for r,z in prof:V.append((r*math.cos(a),r*math.sin(a),z))
    for i in range(seg):
        for j in range(k-1):F.append((i*k+j,((i+1)%seg)*k+j,((i+1)%seg)*k+j+1,i*k+j+1))
    return add(name,V,F,m)
def ball(p,r,m,s=(1,1,1),rot=(0,0,0)):
    bpy.ops.mesh.primitive_uv_sphere_add(segments=48,ring_count=28,radius=r,location=p,rotation=rot);o=bpy.context.object;o.scale=s;o.data.materials.append(m)
    for q in o.data.polygons:q.use_smooth=True
    return o
def tube(pts,r,m,cyc=False,rad=None,res=16):
    c=bpy.data.curves.new('t','CURVE');c.dimensions='3D';c.bevel_depth=r;c.bevel_resolution=8;c.resolution_u=res;c.use_fill_caps=True
    s=c.splines.new('BEZIER');s.bezier_points.add(len(pts)-1);s.use_cyclic_u=cyc
    for i,p in enumerate(pts):
        b=s.bezier_points[i];b.co=p;b.handle_left_type=b.handle_right_type='AUTO'
        if rad:b.radius=rad[i]
    o=bpy.data.objects.new('t',c);bpy.context.collection.objects.link(o);c.materials.append(m);return o
def rslab(w,h,d,r,m,bev=.05,name='s'):
    bpy.ops.mesh.primitive_plane_add(size=1);o=bpy.context.object;o.name=name
    bm=bmesh.new();pts=[]
    for cx,cz,a0 in((w/2-r,h/2-r,0),(-w/2+r,h/2-r,90),(-w/2+r,-h/2+r,180),(w/2-r,-h/2+r,270)):
        for i in range(13):
            a=math.radians(a0+90*i/12);pts.append((cx+r*math.cos(a),-d/2,cz+r*math.sin(a)))
    f=bm.faces.new([bm.verts.new(p) for p in pts]);g=bmesh.ops.extrude_face_region(bm,geom=[f]);bmesh.ops.translate(bm,verts=[v for v in g['geom'] if isinstance(v,bmesh.types.BMVert)],vec=(0,d,0));bmesh.ops.recalc_face_normals(bm,faces=bm.faces)
    bm.to_mesh(o.data);bm.free();o.data.materials.append(m)
    b=o.modifiers.new('b','BEVEL');b.width=bev;b.segments=6;b.limit_method='ANGLE'
    for p in o.data.polygons:p.use_smooth=True
    o.modifiers.new('n','WEIGHTED_NORMAL');return o
def bvh(o):
    bpy.context.view_layer.update();dg=bpy.context.evaluated_depsgraph_get();e=o.evaluated_get(dg);me=e.to_mesh();v=[o.matrix_world@x.co for x in me.vertices];return BVHTree.FromPolygons(v,[tuple(p.vertices) for p in me.polygons])
def hit(t,x,z,off=0):
    h=t.ray_cast(Vector((x,-9,z)),Vector((0,1,0)));return (h[0]+h[1].normalized()*off if h[0] else Vector((x,0,z)))
BLK=lambda:mat('#0d0f16',rough=.25,coat=.6,sss=0,rimf=0)
WHT=lambda:mat('#ffffff',rough=.18,coat=.8,sss=.05,rimf=0)
def face(o,x,z,s=1,look=(0,0),gap=.3,lid=None,lidc=None,mouth='smile',tilt=0,r=.17,tongue=False,dz=0):
    t=bvh(o);k=BLK();w=WHT();out=[]
    for i,sg in enumerate((-1,1)):
        ex=x+sg*gap/2*s;ez=z+sg*dz*s;p=hit(t,ex,ez,.05*s);out.append(ball(p,r*s,w))
        d=Vector((look[0],-1,look[1])).normalized();q=p+d*r*s*.80;pu=ball(q,r*s*.52,k,s=(1,1,.42));pu.rotation_mode='QUATERNION';pu.rotation_quaternion=d.to_track_quat('Z','Y');out.append(pu)
        h=ball(q+Vector((-.045*s,-.045*s,.055*s)),r*s*.13,mat('#ffffff',emit=1.5,rimf=0));out.append(h)
        if lid and lid[i]:
            bpy.ops.mesh.primitive_uv_sphere_add(segments=48,ring_count=32,radius=r*s*1.08,location=p);L=bpy.context.object
            bm=bmesh.new();bm.from_mesh(L.data);bmesh.ops.delete(bm,geom=[v for v in bm.verts if v.co.z<0-1e-4],context='VERTS');bm.to_mesh(L.data);bm.free();L.data.materials.append(lidc or w)
            L.rotation_euler=(math.radians(lid[i]),math.radians(-8*sg),0)
            for q2 in L.data.polygons:q2.use_smooth=True
            out.append(L)
    M={'smile':[(-.26,.02),(-.12,-.07),(.08,-.09),(.27,.03)],'smirk':[(-.24,-.05),(-.05,-.08),(.14,-.04),(.28,.08)],'flat':[(-.2,0),(0,.012),(.2,-.01)],'wob':[(-.28,.0),(-.15,.06),(-.02,-.03),(.12,.05),(.27,-.02)],'big':[(-.34,.05),(-.2,-.1),(.04,-.16),(.26,-.08),(.36,.06)],'sad':[(-.2,-.05),(0,.04),(.2,-.05)]}[mouth]
    mz=z-(.33+(.02 if mouth!='big' else 0))*s
    out.append(tube([hit(t,x+a*s,mz+b*s,.012) for a,b in M],.022*s,k))
    if tongue:
        p=hit(t,x+.08*s,mz-.15*s,.02);out.append(ball(p,.085*s,mat(['#ff5a6e','#e2364f'],rough=.35),s=(1,.45,1.25)))
    return out
def arm(a,b,c,m,hm,r=.045,hr=.13,thumb=None):
    o=[tube([a,b,c],r,m,rad=[1,.85,.8]),ball(c,hr,hm)]
    if thumb:o.append(ball(Vector(c)+Vector(thumb),hr*.52,hm,s=(1,1,1)))
    return o
def group(objs,loc=(0,0,0),rot=(0,0,0),s=1):
    e=bpy.data.objects.new('root',None);bpy.context.collection.objects.link(e)
    bpy.context.view_layer.update()
    for o in bpy.context.scene.objects:
        if o.parent is None and o is not e and not o.get('fix') and not o.get('done') and o.type in('MESH','CURVE'):
            o.parent=e;o['done']=1
    e.location=loc;e.rotation_euler=[math.radians(x) for x in rot];e.scale=(s,s,s);return e
# ---- cast, all standing with lowest point near z=0, facing -Y
def drip(**k):
    m=mat(['#1c55c9','#3f8df0','#7cc4ff','#e9f6ff','#f6fbff'],steps=[0,.3,.55,.57,1],rough=.2,coat=.9,sss=.25,noise=.03,axis=(.05,0,1),scale=.36,rim='#d9b8ff',rimf=.55)
    N=56;V=[];F=[]
    def pt(u,v,sg):
        w=1.0-.05*math.cos(v*math.pi)*.6;q=max(0,(1-abs(u)**5))*max(0,(1-abs(v)**5));t=.36*q**.55*(1+.25*(-v))+.035;return(u*.92*w,sg*t,v*1.22+1.75)
    for sg in(-1,1):
        for i in range(N+1):
            for j in range(N+1):V.append(pt(-1+2*i/N,-1+2*j/N,sg))
    K=(N+1)**2;ix=lambda i,j,s:s*K+i*(N+1)+j
    for s in(0,1):
        for i in range(N):
            for j in range(N):F.append((ix(i,j,s),ix(i+1,j,s),ix(i+1,j+1,s),ix(i,j+1,s)))
    for i in range(N):
        F+=[(ix(i,0,0),ix(i+1,0,0),ix(i+1,0,1),ix(i,0,1)),(ix(i,N,0),ix(i+1,N,0),ix(i+1,N,1),ix(i,N,1)),(ix(0,i,0),ix(0,i+1,0),ix(0,i+1,1),ix(0,i,1)),(ix(N,i,0),ix(N,i+1,0),ix(N,i+1,1),ix(N,i,1))]
    o=add('bag',V,F,m);b=o.modifiers.new('b','BEVEL');b.width=.03;b.segments=4;b.limit_method='ANGLE';s=o.modifiers.new('s','SUBSURF');s.levels=s.render_levels=1
    tm=mat(['#cfe6ff','#ffffff'],rough=.15,coat=.8,sss=.2);mt=mat(['#c9d4e6','#ffffff'],rough=.18,metal=.85,rimf=.3)
    face(o,0,2.02,1.12,look=(.25,-.35),lid=(-62,-62),lidc=mat(['#a9d4ff','#dcefff'],rough=.3),mouth='wob')
    tube([(0,.02,2.98),(-.17,.02,3.12),(0,.02,3.3),(.17,.02,3.12)],.045,tm,cyc=True);tube([(-.02,.35,5.6),(0,.12,3.75),(.06,-.02,3.32),(.0,-.1,3.2),(-.1,-.03,3.27)],.05,mt)
    for x in(-.28,.28):lathe([(0,.2),(.085,.2),(.1,.24),(.1,.5),(.075,.56),(.075,.72)],tm).location=(x,0,0)
    tube([(.28,0,.3),(.3,-.05,-.02),(.75,-.35,-.1),(1.25,-.3,.35),(.95,-.25,.72),(.75,-.3,.35),(1.3,-.35,-.05),(2.3,-.2,.02)],.038,tm)
    arm((-.88,-.02,1.75),(-1.35,-.2,1.5),(-1.32,-.3,2.05),tm,m,thumb=(.09,-.03,.12));arm((.88,-.02,1.7),(1.3,-.15,1.62),(1.42,-.25,1.25),tm,m,thumb=(.1,-.04,.08))
def pill(**k):
    a=mat(['#ff3a1f','#ff5a36','#ff7d4d','#ffa27a'],rough=.22,coat=.9,sss=.15,axis=(.5,0,.8),rim='#ffb0e0',rimf=.35,cz=1.9);g=mat(['#ffffff'],rough=.04,coat=1,sss=0,trans=1,rimf=0)
    R=.72;H=.72
    top=[(R*1.035,1.5)]+[(R*1.035,1.5+H*i/8) for i in range(1,9)]+[(R*1.035*math.cos(t*math.pi/40),1.5+H+R*1.035*math.sin(t*math.pi/40)) for t in range(1,21)]
    o=lathe([(R*.99,1.5),(R*1.02,1.48)]+top,a)
    lathe([(R,1.6)]+[(R,1.6-(1.6-R)*i/8) for i in range(1,9)]+[(R*math.cos(t*math.pi/40),R-R*math.sin(t*math.pi/40)) for t in range(1,21)],g)
    rnd=random.Random(4);cs=[mat(c,rough=.25,coat=.7,rimf=0,sss=.1) for c in('#ff7a52','#ffffff','#7a8cff','#ffc6da')];pts=[]
    for _ in range(9000):
        p=Vector((rnd.uniform(-.6,.6),rnd.uniform(-.6,.6),rnd.uniform(.08,1.12)));r=.105
        c=p.copy();c.z=min(0,p.z-R);lim=R-.03-r
        if Vector((p.x,p.y,c.z)).length>lim or any((p-q).length<2*r*.93 for q in pts):continue
        pts.append(p);ball(p,r,rnd.choice(cs))
    face(o,0,2.28,1.22,look=(-.5,.15),mouth='smirk',tongue=False,dz=.03)
    arm((-.72,-.05,1.85),(-1.15,-.3,1.75),(-1.2,-.4,1.25),a,a,thumb=(-.02,-.05,-.13));arm((.72,-.05,1.85),(1.2,-.25,2.1),(1.12,-.3,2.6),a,a,thumb=(-.1,-.03,.1))
def bell(**k):
    b=mat(['#1d1f73','#4a48d6','#8a72ff','#d59bff'],rough=.28,coat=.7,sss=.12,axis=(-.5,0,.8),rim='#ffb4e2',rimf=.4);r=mat(['#ff4d3a','#ff8a4c'],rough=.2,coat=1,emit=1.1,rimf=0);w=mat(['#e9e6ff','#ffffff'],rough=.25)
    P=[(0,.02),(.28,.02),(.36,.08),(.4,.2),(.42,.5),(.5,.95),(.68,1.4),(.84,1.8),(.88,2.12),(.8,2.42),(.62,2.6),(.5,2.66),(.46,2.66)]
    # smooth profile
    c=[];n=len(P)
    for i in range(n-1):
        p0,p1,p2,p3=P[max(i-1,0)],P[i],P[i+1],P[min(i+2,n-1)]
        for t in range(6):
            t/=6;c.append(tuple(max(0,.5*((2*p1[j])+(-p0[j]+p2[j])*t+(2*p0[j]-5*p1[j]+4*p2[j]-p3[j])*t*t+(-p0[j]+3*p1[j]-3*p2[j]+p3[j])*t**3)) if j==0 else .5*((2*p1[j])+(-p0[j]+p2[j])*t+(2*p0[j]-5*p1[j]+4*p2[j]-p3[j])*t*t+(-p0[j]+3*p1[j]-3*p2[j]+p3[j])*t**3) for j in(0,1)))
    c.append(P[-1]);o=lathe(c,b)
    lathe([(.52,2.6),(.55,2.66),(.52,2.73),(.44,2.75),(.42,2.7)],w);lathe([(.41,2.66),(.41,2.8)]+[(.41*math.cos(t*math.pi/32),2.8+.24*math.sin(t*math.pi/32)) for t in range(1,17)],r)
    face(o,0,2.0,1.25,look=(.1,.55),mouth='big',tongue=True)
    tube([(0,.1,.12),(.1,.45,.05),(.9,.6,.06),(1.5,.1,.05),(1.05,-.45,.05),(.65,-.1,.06),(1.2,.35,.12),(2.6,.5,.05)],.055,b)
    arm((-.78,-.05,1.65),(-1.25,-.2,1.75),(-1.38,-.3,2.3),b,r,thumb=(.1,-.03,.1));arm((.78,-.05,1.65),(1.3,-.2,1.8),(1.35,-.3,2.35),b,r,thumb=(-.1,-.03,.1))
def badge(**k):
    a=mat(['#3f7dff','#7ea6ff','#c79bff','#ff9fae'],rough=.18,coat=1,sss=.08,axis=(.6,0,.7),rim='#ffffff',rimf=.3,scale=.36);s=mat(['#1b2a6b','#3b56c9'],rough=.5,coat=.1);mt=mat(['#d2dbea','#ffffff'],rough=.15,metal=.9,rimf=.2);w=mat(['#ffffff','#eef2ff'],rough=.3)
    o=rslab(1.75,2.45,.17,.24,a,bev=.06);o.location=(0,0,1.45);p=rslab(1.32,1.22,.06,.16,w,bev=.03);p.location=(0,-.1,1.72)
    for i,(ww,z) in enumerate(((1.0,.78),(.66,.55))):q=rslab(ww,.12,.05,.06,s,bev=.02);q.location=(-(1.32-ww)/2,-.1,z)
    sl=rslab(.5,.11,.05,.055,BLK(),bev=.01);sl.location=(0,-.075,2.5)
    face(p,0,1.85,1.15,look=(-.1,-.1),lid=(-78,-40),lidc=a,mouth='flat')
    tube([(0,-.12,2.5),(.0,-.2,2.68),(0,-.02,2.86),(0,.1,2.66),(0,.02,2.5)],.035,mt,cyc=False);lathe([(0,0),(.1,0),(.12,.04),(.12,.3),(.08,.36),(0,.36)],mt).location=(0,-.02,2.84)
    for sg in(-1,1):
        V=[];F=[];n=40
        for i in range(n+1):
            t=i/n;x=sg*(.05+.55*t**1.3);z=3.12+2.7*t;y=.02+.35*t+.12*math.sin(t*5)
            for e in(-1,1):V.append((x+e*.12*math.cos(sg*t*1.2),y+e*.12*math.sin(sg*t*1.2)+.03*sg,z))
        for i in range(n):F.append((2*i,2*i+1,2*i+3,2*i+2))
        r=add('strap',V,F,s);so=r.modifiers.new('so','SOLIDIFY');so.thickness=.025
    arm((-.86,0,1.3),(-1.3,-.15,1.15),(-1.28,-.3,.68),mt,a,thumb=(.1,-.05,-.07));arm((.86,0,1.3),(1.35,-.15,1.4),(1.42,-.3,1.95),mt,a,thumb=(-.11,-.03,.07))
def glove(**k):
    m=mat(['#3d4dff','#6f94ff','#a9a4ff','#e9b3ff'],rough=.26,coat=.8,sss=.2,axis=(.25,0,.9),rim='#ffd0ee',rimf=.4,scale=.36);bpy.ops.object.select_all(action='DESELECT');parts=[ball((0,0,1.1),.86,m,s=(1,.72,1.02))]
    def fin(a,b,r0,r1):
        a=Vector(a);b=Vector(b);n=14
        for i in range(n+1):
            t=i/n;parts.append(ball(a.lerp(b,t),r0+(r1-r0)*t+.03*math.sin(t*math.pi),m))
    fin((-.5,0,1.6),(-.74,-.02,2.42),.24,.215);fin((-.17,0,1.75),(-.24,0,2.82),.25,.22);fin((.19,0,1.75),(.27,0,2.86),.25,.22);fin((.5,0,1.6),(.78,-.02,2.5),.235,.2);fin((.62,-.05,.95),(1.36,-.18,1.42),.25,.21)
    parts.append(ball((0,0,.42),.56,m,s=(1,.8,.8)))
    for p in parts:p.select_set(True)
    bpy.context.view_layer.objects.active=parts[0];bpy.ops.object.join();o=bpy.context.object;bpy.ops.object.transform_apply(location=True,rotation=True,scale=True)
    r=o.modifiers.new('r','REMESH');r.mode='VOXEL';r.voxel_size=.035;r.use_smooth_shade=True;s=o.modifiers.new('s','SMOOTH');s.factor=.6;s.iterations=22
    q=lathe([(.5+.1*math.cos(t*math.pi/12),.12+.1*math.sin(t*math.pi/12)) for t in range(25)],m);q.scale=(1,.82,1)
    q=lathe([(.52,.12),(.5,.3),(.5,.42)],m);q.scale=(1,.82,1)
    face(o,-.04,1.42,1.25,look=(.45,.3),mouth='smile',dz=-.02)
def plaster(**k):
    a=mat(['#ff7a45','#ff9d68','#ffb48f','#ff9fc4'],rough=.42,coat=.3,sss=.18,axis=(.3,0,.9),rim='#ffe0d0',rimf=.35,scale=.36);w=mat(['#fff3ea','#ffffff'],rough=.6,coat=.1);hole=mat('#d9795c',rough=.8,coat=0,rimf=0)
    bend=lambda z:(.42*math.sin((z-1.5)*1.25)+.16*(z-1.5)**2)
    def strip(W,z0,z1,th,rad,m,yo):
        V=[];F=[];n=90;mm=16
        for sd in(0,1):
            for i in range(n+1):
                z=z0+(z1-z0)*i/n;e=min(z-z0,z1-z);h=W if e>=rad else W-rad+math.sqrt(max(0,rad*rad-(rad-e)**2))
                for j in range(mm+1):
                    u=-1+2*j/mm;V.append((u*h,bend(z)+yo+(th if sd else 0)+.05*u*u,z))
        K=(n+1)*(mm+1);I=lambda i,j,s:s*K+i*(mm+1)+j
        for s in(0,1):
            for i in range(n):
                for j in range(mm):F.append((I(i,j,s),I(i+1,j,s),I(i+1,j+1,s),I(i,j+1,s)))
        for i in range(n):
            for j in(0,mm):F.append((I(i,j,0),I(i+1,j,0),I(i+1,j,1),I(i,j,1)))
        for j in range(mm):
            for i in(0,n):F.append((I(i,j,0),I(i,j+1,0),I(i,j+1,1),I(i,j,1)))
        o=add('p',V,F,m);b=o.modifiers.new('b','BEVEL');b.width=.03;b.segments=4;b.limit_method='ANGLE';return o
    o=strip(.62,0,3.05,.12,.6,a,0);p=strip(.56,.98,2.22,.1,.12,w,-.07);t=bvh(o)
    for z in(.3,.5,.7,2.45,2.65,2.83):
        for x in(-.3,-.1,.1,.3):
            if z in(.3,2.83) and abs(x)>.2:continue
            ball(hit(t,x,z,.0),.03,hole,s=(1,.5,1))
    face(p,0,1.78,1.15,look=(-.35,-.45),lid=(-66,-66),lidc=a,mouth='sad')
    arm((-.6,.05,1.35),(-1.02,-.1,1.25),(-1.08,-.3,.82),a,a,thumb=(.1,-.04,-.06));arm((.6,.05,1.35),(1.0,-.15,1.55),(.98,-.35,2.0),a,a,thumb=(-.1,-.03,.08))
CAST=dict(drip=drip,pill=pill,bell=bell,badge=badge,glove=glove,plaster=plaster)
def fix(o):o['fix']=1;return o
def curtain(col,y=2.2,w=16,h=9,amp=.32,freq=3.1):
    m=mat(col,rough=.7,coat=.05,sss=.1,axis=(.06,0,.1),noise=.35,rimf=.12,rim='#ffffff',scale=1,cz=3);V=[];F=[];n=420;k=6;rnd=random.Random(2);ph=[rnd.uniform(0,6) for _ in range(5)]
    for i in range(n+1):
        x=-w/2+w*i/n;yy=amp*math.sin(freq*x+.5*math.sin(.9*x+ph[0]))+amp*.35*math.sin(freq*2.1*x+ph[1])+.12*math.sin(.6*x+ph[2])
        for j in range(k+1):
            t=j/k;V.append((x+.05*math.sin(3*t+x),y+yy*(1-.25*t),-.02+h*t))
    for i in range(n):
        for j in range(k):F.append((i*(k+1)+j,(i+1)*(k+1)+j,(i+1)*(k+1)+j+1,i*(k+1)+j+1))
    return fix(add('cur',V,F,m))
def cyc(col,bump=.0,scale=30,depth=4,rough=.75):
    m=mat(col if isinstance(col,list) else [col,col],rough=rough,coat=.0,sss=0,rimf=0,axis=(.05,0,.12),noise=.25,scale=1,cz=3);n=m.node_tree.nodes;l=m.node_tree.links
    if bump:
        t=n.new('ShaderNodeTexNoise');t.inputs['Scale'].default_value=scale;t.inputs['Detail'].default_value=8;c=n.new('ShaderNodeTexCoord');l.new(c.outputs['Object'],t.inputs['Vector']);b=n.new('ShaderNodeBump');b.inputs['Strength'].default_value=bump;b.inputs['Distance'].default_value=.05;l.new(t.outputs[0],b.inputs['Height']);l.new(b.outputs[0],next(x for x in n if x.type=='BSDF_PRINCIPLED').inputs['Normal'])
    P=[(-14,0)]+[(depth-2+2*math.sin(a*math.pi/40),2-2*math.cos(a*math.pi/40)) for a in range(21)]+[(depth,14)];V=[];F=[]
    for y,z in P:V+=[(-16,y,z),(16,y,z)]
    for i in range(len(P)-1):F.append((2*i,2*i+1,2*i+3,2*i+2))
    return fix(add('cyc',V,F,m))
def light(loc,rot,size,e,col='#ffffff'):
    d=bpy.data.lights.new('a','AREA');d.energy=e;d.size=size;d.color=hexc(col)[:3];o=bpy.data.objects.new('a',d);bpy.context.collection.objects.link(o);o.location=loc;o.rotation_euler=(Vector(rot)-Vector(loc)).to_track_quat('-Z','Y').to_euler();return o
def stage(cam,tgt,lens,wd=.5,wc='#dfe9ff',key=700,rimc='#ff9bd0',rim=350):
    c=bpy.data.cameras.new('c');c.lens=lens;o=bpy.data.objects.new('c',c);bpy.context.collection.objects.link(o);o.location=cam;o.rotation_euler=(Vector(tgt)-Vector(cam)).to_track_quat('-Z','Y').to_euler();S=bpy.context.scene;S.camera=o
    w=bpy.data.worlds.new('w');S.world=w;w.use_nodes=True;b=next(x for x in w.node_tree.nodes if x.type=='BACKGROUND');b.inputs[0].default_value=hexc(wc);b.inputs[1].default_value=wd
    light((-4.5,-5,7),(0,0,1.4),3.2,key,'#fff6ec');light((4.8,.6,3.6),(0,0,1.6),2,rim,rimc);light((3,-6,2),(0,0,1.5),4,key*.18,'#cfe0ff')
def render(path,w,h,spp):
    S=bpy.context.scene;S.render.engine='CYCLES';c=S.cycles;c.device='CPU';c.samples=spp;c.use_denoising=True;c.max_bounces=7;c.use_adaptive_sampling=True;c.adaptive_threshold=.03;S.render.resolution_x=w;S.render.resolution_y=h;S.render.threads_mode='AUTO';S.view_settings.view_transform='AgX'
    try:S.view_settings.look='AgX - High Contrast'
    except Exception as e:print(e)
    S.render.image_settings.file_format='PNG';S.render.filepath=path;bpy.ops.render.render(write_still=True)
