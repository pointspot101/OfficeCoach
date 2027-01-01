import sys,os,re,json,time,difflib,subprocess,numpy as np
from tidy import tidy
g=sys.argv[1]; G={'ko':{'jung':1,'an':7},'en':{'jung':'af_heart','an':'am_michael'},'ja':{'jung':'jf_alpha','an':'jm_kumo'}}[g]
from lib import *
rec=asr(g)
if g=='ko': T=tts()
else:
    from kokoro_onnx import Kokoro
    K=Kokoro('kokoro-v1.0.onnx','voices-v1.0.bin')
    if g=='ja':
        from misaki import ja; J=ja.JAG2P()
def make(t,who,k):
    v=G[who]
    if g=='ko': return say(T,t,v,'ko',1.05 if who=='jung' else 1.0,8+2*k)
    if g=='en': return K.create(t,voice=v,lang='en-us',speed=1-.05*k)
    p=J(t); p=p if isinstance(p,str) else p[0]; return K.create(p,voice=v,speed=1.1-.07*k,is_phonemes=True)
norm=lambda s:re.sub(r'[\W_]+','',s.lower())
if g=='ja':
    from misaki import ja as _j
    def norm(s):
        p=J(s); p=p if isinstance(p,str) else p[0]; return re.sub(r'[\W_ːʔ]+','',p)
seen={}
for l in open(g+'.tsv',encoding='utf8'):
    k,who,key,sp=l.rstrip('\n').split('\t')
    for w in (('jung','an') if who=='*' else (who,)): seen[(w,key)]=sp
log=open(g+'.log','a',encoding='utf8'); t0=time.time(); n=0
for (w,key),sp in sorted(seen.items(),key=lambda x:(x[0][0]!='jung',x[1])):
    o='out/%s/%s/%s.mp3'%(g,w,key)
    if os.path.exists(o): n+=1; continue
    os.makedirs(os.path.dirname(o),exist_ok=True); t=tidy(sp,g); best=None
    for k in range(3 if g=='ko' else 2):
        a,sr=make(t,w,k); a=np.asarray(a,dtype=np.float32); h=hear(rec,a,sr); r=difflib.SequenceMatcher(None,norm(t),norm(tidy(h,g)),autojunk=False).ratio()
        if best is None or r>best[0]: best=(r,a,sr,h)
        if r>=.88: break
    r,a,sr,h=best; i=np.nonzero(abs(a)>.008)[0]; a=a[max(0,i[0]-int(.03*sr)):i[-1]+int(.12*sr)] if len(i) else a
    m=abs(a)>.02; a=np.clip(a*(.1/max(1e-4,float(np.sqrt((a[m]**2).mean())))),-.97,.97)
    p=subprocess.run(['ffmpeg','-loglevel','error','-y','-f','f32le','-ar',str(sr),'-ac','1','-i','-','-ar','24000','-b:a','32k','-write_xing','0','-id3v2_version','0',o+'.tmp.mp3'],input=a.astype('<f4').tobytes()); assert p.returncode==0; os.replace(o+'.tmp.mp3',o); n+=1
    log.write('%.2f\t%s\t%s\t%.1f\t%s\t%s\n'%(r,w,key,len(a)/sr,t,h)); log.flush()
    if n%100==0: print(g,n,len(seen),round(time.time()-t0),flush=True)
print(g,'끝',n,round(time.time()-t0),flush=True)
