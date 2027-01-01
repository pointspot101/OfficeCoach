ROOT=(__import__('os').path.dirname(__import__('os').path.dirname(__import__('os').path.abspath(__file__)))+'/')
import json
k=json.load(open(ROOT+'lang/keys.json')); T={'en':{},'ja':{}}; bad=0
SKIPK=[r'\[?([A-Z]\d+)\]?에 \[(=.+)\][을를] 입력하세요\.',r'[A-Z]\d+(:[A-Z]\d+)? := =[\s\S]*']
import re
for f in k: k[f]=[x for x in k[f] if not (f=='LessonsExcel.cs' and any(re.fullmatch(p,x) for p in SKIPK))]
for f in k:
    L=open(ROOT+'lang/t/'+f+'.txt',encoding='utf8').read().split('\n')[:-1]; i=0
    for l in L:
        if l.startswith('@'):
            x=k[f][i] if i<len(k[f]) else None
            if x is None or not (x.startswith(l[1:]) or json.dumps(x,ensure_ascii=False)[1:-1].startswith(l[1:])): print(f,'어긋남',l,'| 실제',(x or '')[:40],'위치',i); bad+=1; break
        else:
            a=l.split(' || '); assert len(a)==2,(f,l); 
            if i<len(k[f]):
                for g,v in zip(('en','ja'),a): T[g][k[f][i]]=v.replace('\\n','\n').replace('\\r','\r')
            i+=1
    if i!=len(k[f]): print(f,'줄 수',i,len(k[f])); bad+=1
import re,os
for g in T:
    for q,v in T[g].items():
        a=set(re.findall(r'\{\d\}',q)); b=set(re.findall(r'\{\d\}',v))
        if b-a: print('자리 번호',g,q,v)
    os.makedirs(ROOT+'lang/'+g,exist_ok=True); json.dump(T[g],open(ROOT+f'lang/{g}/table.json','w',encoding='utf8'),ensure_ascii=False,indent=0)
print('문제',bad,len(T['en']),len(T['ja']))
