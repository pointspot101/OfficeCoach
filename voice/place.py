# 만들어 둔 목소리(voice/out/언어/안내자/지문.mp3)를 각 판 폴더에 넣는다. 없으면 건너뛰고, 그 판은 윈도우 음성으로 읽는다
import os,sys,shutil
R=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))+'/'; V=R+'voice/out/'; n=0; miss=0
K={'Excel':'Excel','Word':'Word','Ppt':'PowerPoint','Hwp':'Hwp'}
def rows(g):
    for l in open(R+'voice/%s.tsv'%g,encoding='utf8'):
        k,w,key,_=l.rstrip('\n').split('\t'); yield k,(('jung','an') if w=='*' else (w,)),key
def put(g,who,key,to):
    global n,miss
    s=V+'%s/%s/%s.mp3'%(g,who,key)
    if not os.path.exists(s): miss+=1; return
    os.makedirs(to+'/voice/'+who,exist_ok=True); shutil.copyfile(s,to+'/voice/%s/%s.mp3'%(who,key)); n+=1
for g in('ko','en','ja'):
    if not os.path.isdir(V+g): print(g,'목소리 없음'); continue
    for k,ws,key in set(rows(g)):
        if len(sys.argv)>1: ts=[R+'build/store/files'+('' if g=='ko' else '/'+g)]
        else: ts=[R+'build/ed'+('' if g=='ko' else '_'+g)+'/'+K[x] for x in K if (k=='*' or k==x) and (x!='Hwp' or g=='ko')]
        for t in ts:
            for w in ws: put(g,w,key,t)
print('목소리',n,'개 넣음, 없음',miss)
