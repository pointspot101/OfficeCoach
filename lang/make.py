# 한국어 소스(src)를 번역표로 바꿔 다른 언어 소스를 만든다. 한국어 소스는 고치지 않는다
#   python3 make.py keys      번역할 글 목록(keys.json)을 만든다
#   python3 make.py en        build/src_en 을 만든다. 빠진 번역이 있으면 멈춘다
# 글이 + 로 이어진 곳은 {0} {1} 자리로 묶어 한 문장으로 번역한다. 을/를 같은 조사는 번역에서 안 쓰면 된다
import re,os,sys,json,glob,shutil
R=(__import__('os').path.dirname(__import__('os').path.dirname(__import__('os').path.abspath(__file__)))+'/'); KO=re.compile('[가-힣]'); STOP={',',';','?',':','=>','==','!=','&&','||','=','<','>','??','return','+=','<=','>=','-','*','/','{','}','case','throw','!','new','in','+'}
TOK=re.compile(r'''//[^\n]*|/\*.*?\*/|@"(?:[^"]|"")*"|"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])+'|\#[^\n]*|=>|==|!=|&&|\|\||\?\?|\+=|<=|>=|\+\+|--|[A-Za-z_가-힣][A-Za-z0-9_가-힣]*|\d+(?:\.\d+)?[a-z]?|\s+|.''',re.S)
def unq(t): return t[2:-1].replace('""','"') if t[0]=='@' else json.loads(re.sub(r"\\'","'",t.replace('\\v','\\u000b').replace('\\0','\\u0000')))
def quo(s): return json.dumps(s,ensure_ascii=False).replace('\\u000b','\\v')
def isstr(t): return isinstance(t,str) and (t[0]=='"' or t[:2]=='@"')
def tree(tokens):
    root=[]; st=[root]
    for t in tokens:
        if t in('(','[','{'): n=[t]; st[-1].append(n); st.append(n)
        elif t in(')',']','}'): st[-1].append(t); st.pop()
        else: st[-1].append(t)
    return root
class Tr:
    def __init__(s,table): s.t=table; s.used={}; s.miss=[]; s.file=''
    def look(s,k):
        s.used.setdefault(k,s.file)
        if s.t is None: return k
        if k.startswith('\n실행 취소|undo'):      # 단추 그림 표는 이름만 바꾼다
            seen=set(); o=[]
            for l in k.strip('\n').split('\n'):
                nm=s.look(l.split('|')[0])
                if nm not in seen: seen.add(nm); o.append(nm+'|'+l.split('|',1)[1])
            return '\n'+'\n'.join(o)
        if k not in s.t and json.dumps(k,ensure_ascii=False)[1:-1] in HWP: return '(HWP %d)'%(sorted(HWP).index(json.dumps(k,ensure_ascii=False)[1:-1]))
        if k in s.t: return s.t[k]
        for p,f in s.rules:
            m=p.fullmatch(k)
            if m: return f(m)
        s.miss.append((s.file,k)); return k
    rules=[]
    def flat(s,n): return ''.join(x if isinstance(x,str) else s.walk(x) for x in n)
    def walk(s,n):
        # n 은 괄호 묶음 하나. + 로 이어진 글을 찾는다
        out=[]; i=0; L=len(n)
        ws=lambda t:isinstance(t,str) and (t.isspace() or t[:2] in('//','/*'))
        # 피연산자로 자른다
        seg=[]; cur=[]
        for t in n:
            if isinstance(t,str) and not ws(t) and (t in STOP or t[0]=='#'): seg.append(('x',cur)); seg.append(('op',t)); cur=[]
            else: cur.append(t)
        seg.append(('x',cur)); k=0
        while k<len(seg):
            if seg[k][0]=='op': out.append(seg[k][1]); k+=1; continue
            # + 로 이어진 묶음
            ch=[seg[k][1]]; e=k
            while e+2<len(seg) and seg[e+1]==('op','+') and [x for x in seg[e][1] if not ws(x)] and [x for x in seg[e+2][1] if not ws(x)]: ch.append(seg[e+2][1]); e+=2
            head='';end=''
            if len(ch)>1:
                c0=[i for i,x in enumerate(ch[0]) if not ws(x)]; c1=[i for i,x in enumerate(ch[-1]) if not ws(x)]
                if len(c0)>1 and isinstance(ch[0][c0[0]],str) and ch[0][c0[0]] in '([{': head=''.join(ch[0][:c0[0]+1]); ch[0]=ch[0][c0[0]+1:]
                if len(c1)>1 and isinstance(ch[-1][c1[-1]],str) and ch[-1][c1[-1]] in ')]}': end=''.join(ch[-1][c1[-1]:]); ch[-1]=ch[-1][:c1[-1]]
            core=[[x for x in c if not ws(x)] for c in ch]; lone=[len(c)==1 and isstr(c[0]) for c in core]
            if len(ch)>1 and any(l and KO.search(unq(c[0])) for l,c in zip(lone,core)) :
                lead=''.join(ch[0][:next(i for i,x in enumerate(ch[0]) if not ws(x))]); tail=[]
                while ws(ch[-1][-1]): tail.insert(0,ch[-1].pop())
                tpl='';args=[]
                for c,l,raw in zip(core,lone,ch):
                    if l: tpl+=unq(c[0]).replace('{','{{').replace('}','}}')
                    else: tpl+='{%d}'%len(args); a=s.walk(raw).strip(); args.append(a)
                if not args: r=quo(s.look(tpl.replace('{{','{').replace('}}','}')))
                else:
                    v=s.look(tpl); r='string.Format('+quo(v)+', '+', '.join(args)+')'
                out.append(head+lead+r+''.join(tail)+end)
            else:
                out.append(head)
                for j,c in enumerate(ch):
                    if j: out.append('+')
                    for x in c:
                        if isinstance(x,list): out.append(s.walk(x))
                        elif isstr(x) and (KO.search(unq(x)) or (s.t and unq(x) in s.t)): out.append(quo(s.look(unq(x))))
                        else: out.append(x)
                out.append(end)
            k=e+1
        return ''.join(out)
def rooted(s,src): return s.walk(tree(TOK.findall(src)))
SKIP={'LessonsHwp.cs'}; OWN={'Course.cs','Edition.cs','Assembly.cs'}
HWP=set(l for l in open(R+'lang/hwp_only.txt',encoding='utf8').read().split('\n') if l)
def sources():
    for f in sorted(glob.glob(R+'src/*.cs')):
        n=os.path.basename(f)
        if n in OWN: continue
        t=open(f,encoding='utf-8-sig').read()
        if n in SKIP: t='namespace OfficeCoach { public static class HwpLessons { public static readonly Lesson[] All = { }; } }'
        if n=='LessonsExcel.cs': a=t.index('F_("서류 양식", "견적서"'); t=t[:a]+'//@FORMS\n'+t[t.rindex('});\n}\n}'):]
        if n=='LessonsWord.cs': a=t.index('    DocKit.Make(F, "업무 보고서"'); t=t[:a]+'//@FORMS\n'+t[t.index('    K.MeetingNotice()'):]
        if n=='LessonsPpt.cs': a=t.index('    Form("업무 제안서"'); t=t[:a]+'//@FORMS\n'+t[t.rindex('    };\n}'):]
        if n=='Hwp.cs': t=re.sub(r'//[^\n]*','',t)
        yield n,t
def pick(src,lang):
    src=re.sub(r'/\*(en|ja) (.*?)\*/',lambda x:x[2] if x[1]==lang else '',src,flags=re.S); i=0 if lang=='en' else 1
    return re.sub(r'@?"(?:\\.|[^"\\])*"',lambda x:x[0] if ' || ' not in x[0] else '"'+x[0][1:-1].split(' || ')[i]+'"',src)
def build(lang):
    table={}; D=R+'lang/'+lang+'/'
    for f in sorted(glob.glob(D+'*.json')): table.update(json.load(open(f,encoding='utf8')))
    sys.path.insert(0,R+'lang'); import rules; P=rules.patch(lang)
    s=Tr(table)
    def inner(x): return re.sub(r'"([^"]*)"',lambda q:'"'+(s.look(q[1]) if KO.search(q[1]) else q[1])+'"',x)
    s.rules=[(re.compile(r'\[?([A-Z]\d+)\]?에 \[(=.+)\][을를] 입력하세요\.'),lambda q:('In [%s], type [%s].' if lang=='en' else '[%s] に [%s] を入力してください。')%(q[1],inner(q[2]))),(re.compile(r'[A-Z]\d+(:[A-Z]\d+)? := =[\s\S]*'),lambda q:inner(q[0]))]; O=R+'build/src_'+lang+'/'; shutil.rmtree(O,ignore_errors=True); os.makedirs(O)
    for f in sorted(OWN): open(O+f,'w',encoding='utf8').write(pick(open(R+'lang/'+f,encoding='utf8').read(),lang))
    s.file='Kit.cs'; open(O+'Kit.cs','w',encoding='utf8').write(rooted(s,pick(open(R+'lang/Kit.cs',encoding='utf8').read(),lang)))
    for n,t in sources():
        s.file=n
        if n=='Speech.cs': a=t.index('        static readonly string[][] Words'); t=t[:a]+'//@SPOKEN\n    }\n}\n'
        r=rooted(s,t).replace('//@SPOKEN',pick(open(R+'lang/Spoken.cs',encoding='utf8').read(),lang))
        for a,b in P.get(n,[]):
            assert a in r,(n,a[:80]); r=r.replace(a,b)
        if '//@FORMS' in r: s.file=n+'(서류)'; r=r.replace('//@FORMS',rooted(s,pick(open(R+'lang/'+n.replace('.cs','Forms.cs'),encoding='utf8').read(),lang)))
        left=[l for l in re.findall(r'"(?:\\.|[^"\\])*"',re.sub(r'//[^\n]*','',r)) if KO.search(l)] if not s.miss else []
        if left: print(n,'한국어가 남음',left[:5])
        open(O+n,'w',encoding='utf8').write(r)
    for f,k in s.miss: print('번역 없음',f,quo(k))
    un=[k for k in table if k not in s.used]; print(lang,'쓴 글',len(s.used),'빠진 글',len(s.miss),'안 쓰는 번역',len(un)); 
    if un: print(un[:8])
    return len(s.miss)
if __name__=='__main__':
    if sys.argv[1]=='keys':
        s=Tr(None)
        for n,t in sources():
            s.file=n
            if n=='Speech.cs': t=t[:t.index('        static readonly string[][] Words')]
            rooted(s,t)
        by={}
        for k,f in s.used.items(): (k.startswith('\n실행 취소|undo') or json.dumps(k,ensure_ascii=False)[1:-1] in HWP) or by.setdefault(f,[]).append(k)
        json.dump(by,open(R+'lang/keys.json','w',encoding='utf8'),ensure_ascii=False,indent=0)
        for f,v in by.items(): print(f,len(v),sum(map(len,v)))
        print(len(s.used))
    else: sys.exit(1 if build(sys.argv[1]) else 0)
