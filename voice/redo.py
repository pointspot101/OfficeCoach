# 점수가 낮거나 읽는 글이 바뀐 것만 여러 번 만들어 가장 정확한 것을 고른다
import sys,re,os,difflib,subprocess,numpy as np
from tidy import tidy; from lib import *
g=sys.argv[1]; rec=asr(g); norm=lambda s:re.sub(r'[\W_]+','',s.lower())
if g=='ko':
    G={'jung':1,'an':7}; T=tts()
    def say2(t,w,st,v): return say(T,t,G[w],g,v,st)
else:
    from kokoro_onnx import Kokoro; from misaki import ja
    K=Kokoro('kokoro-v1.0.onnx','voices-v1.0.bin'); J=ja.JAG2P(); G={'jung':'jf_alpha','an':'jm_kumo'}
    ph=lambda s:(lambda p:p if isinstance(p,str) else p[0])(J(s))
    norm=lambda s:re.sub(r'[\W_ːʔ]+','',ph(s))
    def say2(t,w,st,v): return K.create(ph(t),voice=G[w],speed=v*1.08,is_phonemes=True)
sp={}; 
for l in open(g+'.tsv',encoding='utf8'): k,w,key,s=l.rstrip('\n').split('\t'); sp[key]=s
R=[l.rstrip('\n').split('\t') for l in open(g+'.log',encoding='utf8')]
for r in R:
    t=tidy(sp[r[2]],g)
    if float(r[0])>=.8 and t==r[4]: continue
    b=(float(r[0]) if t==r[4] else -1,None)
    for st,v in ((10,.95),(12,1.0),(16,.9),(8,.88))[:4 if g=='ko' else 2]:
        a,sr=say2(t,r[1],st,v); h=hear(rec,a,sr); q=difflib.SequenceMatcher(None,norm(t),norm(tidy(h,g)),autojunk=False).ratio()
        if q>b[0]: b=(q,a,sr,h)
        if q>=.95: break
    if b[1] is None: continue
    q,a,sr,h=b; i=np.nonzero(abs(a)>.008)[0]; a=a[max(0,i[0]-int(.03*sr)):i[-1]+int(.12*sr)]; m=abs(a)>.02; a=np.clip(a*(.1/float(np.sqrt((a[m]**2).mean()))),-.97,.97)
    o='out/%s/%s/%s.mp3'%(g,r[1],r[2]); subprocess.run(['ffmpeg','-loglevel','error','-y','-f','f32le','-ar',str(sr),'-ac','1','-i','-','-ar','24000','-b:a','32k','-write_xing','0','-id3v2_version','0',o],input=a.astype('<f4').tobytes(),check=True)
    print(r[0],'->','%.2f'%q,r[1],t[:40],'|',h[:40],flush=True)
