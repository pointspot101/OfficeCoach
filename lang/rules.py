# 번역표만으로 안 되는 곳: 코드에서 바꿀 부분
def patch(g):
    en=g=='en'; font='Segoe UI' if en else 'Yu Gothic UI'; lc='409' if en else '411'
    P={'View.cs':[('"Malgun Gothic"','"%s"'%font),('Opt(%s, false, () => { toList'%('"Replace"' if en else '"置換"'),'Opt(%s, false, () => { toList'%('"Change"' if en else '"変える"'))],
       'Icons.cs':[('Malgun Gothic',font),('label.Substring(3)','label.Substring(%d)'%(3 if en else 4))],
       'Point.cs':[('"Malgun Gothic"','"%s"'%font),('p.Substring(3)','p.Substring(%d)'%(3 if en else 4))],
       'Side.cs':[('"Malgun Gothic"','"%s"'%font),(', "Hwp" };',' };'),('i < 4','i < Kinds.Length')],
       'Speech.cs':[('Language=412','Language='+lc)],
       'LessonsExcel.cs':[('public static class ExcelLessons','public static partial class ExcelLessons')]}
    if en: P['View.cs']+=[('Add("From Beginning"','Add("Start over"')]; P['DocKit.cs']=[('t.Length > 18 ? t.Substring(0, 17)','t.Length > 42 ? t.Substring(0, 41)')]; P['Point.cs']+=[('{ "Total", "AutoSum" }','{ "AutoSum", "Sum" }')]
    if en: P['View.cs']+=[('ch ? 0 : S(64)','ch ? 0 : S(86)')]
    else:       # 일본어는 띄어쓰기가 없으므로 글자 사이에서 줄을 바꾼다. 가타카나 낱말과 닫는 부호는 떼지 않는다
        P['View.cs']+=[('"Consolas"','"MS Gothic"')]
        k='[\\u30A0-\\u30FF]+[、。！？」）]*|[\\u3040-\\u309F\\u4E00-\\u9FFF々][、。！？」）っゃゅょぁぃぅぇぉー]*'
        P['View.cs']+=[('[^\\s\\[]+|\\s+|\\["',k+'|[^\\s\\[\\u3040-\\u9FFF]+|\\s+|\\["')]
    return P
