import re
L='ABCDEFGHIJKLMNOPQRSTUVWXYZ'
HA=dict(zip(L,'에이 비 씨 디 이 에프 지 에이치 아이 제이 케이 엘 엠 엔 오 피 큐 알 에스 티 유 브이 더블유 엑스 와이 제트'.split()))
JA=dict(zip(L,'エー ビー シー ディー イー エフ ジー エイチ アイ ジェイ ケー エル エム エヌ オー ピー キュー アール エス ティー ユー ブイ ダブリュー エックス ワイ ゼット'.split()))
W={'ko':dict(IF='이프',SUM='썸',VLOOKUP='브이룩업',COUNTIF='카운트이프',RIGHT='라이트',COUNT='카운트',COUNTA='카운트에이',Hello='헬로',SWOT='스왓',TIME='타임',AND='앤드',OR='오어',YEAR='이어',DAY='데이',FALSE='폴스',TODAY='투데이',VIP='브이아이피',Sub='서브',mm='밀리미터'),
'ja':dict(IF='イフ',SUM='サム',VLOOKUP='ブイルックアップ',COUNTIF='カウントイフ',RIGHT='ライト',COUNT='カウント',COUNTA='カウントエー',Hello='ハロー',SWOT='スウォット',TIME='タイム',AND='アンド',OR='オア',YEAR='イヤー',DAY='デイ',FALSE='フォルス',VIP='ブイアイピー',Sub='サブ',mm='ミリ',OK='オーケー')}
N='영일이삼사오육칠팔구'
def sino(n):
    n=int(n); 
    if n==0: return '영'
    o=''
    for u,k in ((1000,'천'),(100,'백'),(10,'십'),(1,'')):
        q,n=divmod(n,u)
        if q: o+=('' if q==1 and k else N[q])+k
    return o
NA=['','한','두','세','네','다섯','여섯','일곱','여덟','아홉','열','열한','열두']
def big(n):
    n=int(n)
    if n<10000: return sino(n)
    a,b=divmod(n,10000); return ('' if a==1 else (big(a) if a>=10000 else sino(a)))+'만'+(' '+sino(b) if b else '')
def kon(s):
    s=re.sub(r'(?<=\d),(?=\d{3})','',s)
    s=re.sub(r'(?<![\d.])(\d{1,2}) ?(번째|줄|칸|시간|시|번|개|명|장|가지|곳|군데|쪽씩|단계)(?!형)',lambda m:(NA[int(m[1])] if 0<int(m[1])<=12 and not (m[2]=='번' and False) else sino(m[1]))+' '+m[2],s)
    s=re.sub(r'(\d+)\.(\d+)',lambda m:sino(m[1])+'점 '+''.join(N[int(c)] if c!='0' else '영' for c in m[2]),s)
    return re.sub(r'\d+',lambda m:big(m[0]),s)
def tidy(s,g):
    s=re.sub(r'(SUM|COUNTA?|TODAY)(?=\s+[A-Z]\d)',r'\1,',s)
    if g=='en':
        s=re.sub(r'(equals|times|plus)(?=[A-Z])',r'\1 ',s); s=re.sub(r'([A-Z]\d+):([A-Z]\d+)',r'\1 to \2',s); s=s.replace('#N/A','the N A error').replace('/',' slash '); s=re.sub(r'\bSUM\b','sum',s); s=re.sub(r'\bCOUNTIF\b','count if',s); s=re.sub(r'\bCOUNTA\b','count A',s); s=re.sub(r'\bVLOOKUP\b','V lookup',s); s=re.sub(r'\bPivotTables?\b','pivot table',s)
        s=re.sub(r'\b(IF|AND|OR|RIGHT|COUNT|TIME|YEAR|DAY|TODAY|FALSE|TRUE)\b',lambda m:m.group().lower(),s)
        return re.sub(r'\s+',' ',s).strip()
    if g=='ko':
        s=re.sub(r'#N/A','엔에이 오류',s); s=re.sub(r'([A-Z]\d+):([A-Z]\d+)',r'\1에서 \2',s)
        s=re.sub(r'(?<![A-Za-z])([A-Z])(\d+)',lambda m:HA[m[1]]+' '+sino(m[2]),s)
        s=re.sub(r'(\d+)-(\d+)',r'\1 다시 \2',s).replace('머리글/바닥글','머리글, 바닥글').replace('시프트 ~','시프트 물결표').replace('~','부터 ').replace('%',' 퍼센트')
        s=kon(re.sub(r'(\d+):(\d\d)',lambda m:m[1]+'시'+('' if m[2]=='00' else ' '+str(int(m[2]))+'분'),s))
        s=re.sub(r'나누기는 / ','나누기는 빗금 ',s).replace('/',' ')
    else:
        for q,w in zip('123456789','ひとつ ふたつ みっつ よっつ いつつ むっつ ななつ やっつ ここのつ'.split()): s=re.sub(r'(?<!\d)'+q+'つ',w,s)
        s=re.sub(r'(?<!\d)1人','ひとり',s); s=re.sub(r'(?<!\d)2人','ふたり',s); s=s.replace('間の""は','間の記号は')
        s=re.sub(r'#N/A','エヌエーのエラー',s); s=re.sub(r'([A-Z]\d+):([A-Z]\d+)',r'\1から\2',s).replace('半角/全角','半角全角').replace(' / ',' スラッシュ ').replace('/','、').replace('%','パーセント')
    T=HA if g=='ko' else JA
    def f(m):
        w=m.group()
        if w in W[g]: return W[g][w]
        return ''.join(T[c] for c in w.upper())
    s=re.sub(r'[A-Za-z]+',f,s); s=s.replace(':',',')
    if g=='ja': s=re.sub(r'(?<=[^\x00-\x7f]) | (?=[^\x00-\x7f])','',s).replace(',','、')
    return re.sub(r'\s+',' ',s).strip()
