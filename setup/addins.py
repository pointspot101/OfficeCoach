# -*- coding: utf-8 -*-
"""추가 기능을 직접 등록하는 묶음(build/dist/OfficeCoachAddins.zip)을 만든다. build_setup.sh 다음에 실행한다"""
import os, zipfile
os.chdir(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
V = '3.3.0'; C = '© 2026 Pointspot101. '
KO = {'Excel': ('엑셀', '를'), 'Word': ('워드', '를'), 'PowerPoint': ('파워포인트', '를')}
G = {
 'ko': dict(dir='한국어', ed='build/ed/', fm='forms/', head='정보원·안보원의 문서 교실', file='%s 추가하는 방법.txt', sub='%s판', text='''{n}에만 들어가는 추가 기능입니다. 다른 프로그램에는 아무것도 넣지 않습니다.

이미 {n}판을 추가했다면: {n}{j} 모두 닫고, 쓰던 {n}판 폴더에 이 폴더의 파일을 덮어쓰면 됩니다. 다시 추가하지 않아도 됩니다.

1. 이 폴더를 지우지 않을 곳에 둡니다. 추가한 뒤에는 옮기거나 지우지 마세요.
2. {n} > 파일 > 옵션 > 추가 기능
3. 맨 아래 관리: [COM 추가 기능] 선택 > [이동]
4. [추가] > 이 폴더의 {k}Coach64.dll 선택 > 확인
   "유효한 Office 추가 기능이 아닙니다"가 나오면 {k}Coach32.dll 을 고르세요.
   "인터넷에서 받은 파일이라..." 창이 나오면 [예]를 누르면 됩니다.
5. 위쪽 메뉴에 [따라하기] 탭이 생깁니다. 안 보이면 {n}{j} 껐다 켜세요.

언어를 바꾸려면 {n}{j} 모두 닫고, 쓰던 폴더를 바꿀 언어의 {n} 폴더 내용으로 덮어쓰세요.

빼기: 같은 창에서 체크를 끄거나 [제거]
'''),
 'en': dict(dir='English', ed='build/ed_en/', fm='lang/forms/en/', head="Agents' Document Class", file='How to add it to %s.txt', sub='%s', text='''This add-in goes into {n} only. Nothing is added to other programs.

1. Put this folder somewhere permanent. Do not move or delete it after adding the add-in.
2. In {n}, go to File > Options > Add-ins.
3. At the bottom, set Manage to [COM Add-ins] and click [Go].
4. Click [Add], choose {k}Coach64.dll in this folder and click OK.
   If {n} says it is not a valid Office add-in, choose {k}Coach32.dll instead.
   If a message says the file came from the internet, click [Yes].
5. A [Coach] tab appears on the ribbon. If you do not see it, close and reopen {n}.

To change the language, close {n} and copy the files from the {n} folder of the other language over this folder.

To remove it, clear the check box in the same window or click [Remove].
'''),
 'ja': dict(dir='日本語', ed='build/ed_ja/', fm='lang/forms/ja/', head='情報員と保安員の文書教室', file='%s に追加する方法.txt', sub='%s', text='''{n} だけに入るアドインです。ほかのソフトには何も追加しません。

1. このフォルダーを、削除しない場所に置きます。追加した後は移動や削除をしないでください。
2. {n} で [ファイル] > [オプション] > [アドイン] を開きます。
3. 一番下の [管理] で [COM アドイン] を選び、[設定] を押します。
4. [追加] を押し、このフォルダーの {k}Coach64.dll を選んで OK を押します。
   有効な Office アドインではないと表示されたら、{k}Coach32.dll を選んでください。
   インターネットから入手したファイルだと表示されたら、[はい] を押してください。
5. 上のメニューに [練習ガイド] タブが出ます。出ないときは {n} を開き直してください。

言語を変えるときは、{n} を閉じてから、変えたい言語の {n} フォルダーの中身でこのフォルダーを上書きしてください。

外すときは、同じ画面でチェックを外すか [削除] を押します。
''')}
first = '''정보원·안보원의 문서 교실 {v}
쓰는 언어의 폴더를 열고, 쓰는 프로그램 폴더 안의 "추가하는 방법.txt"를 따라 하세요. 한 번에 넣으려면 이 묶음 대신 OfficeCoachSetup.exe 를 쓰세요. 둘 다 할 필요는 없습니다.

Agents' Document Class {v}
Open the folder for your language, then the folder for your program, and follow the text file inside. For a one-click install, use OfficeCoachSetup.exe instead. You do not need both.

情報員と保安員の文書教室 {v}
使う言語のフォルダーを開き、使うソフトのフォルダーにあるテキストの手順に従ってください。まとめて入れるときは、代わりに OfficeCoachSetup.exe を使います。両方は必要ありません。

© 2026 Pointspot101. 정보원, 안보원 캐릭터와 그림의 무단 복제, 수정, 재배포, 상업적 이용을 금지합니다.
The characters and artwork may not be copied, modified, redistributed or used commercially without permission.
キャラクターと絵の無断複製、改変、再配布、商用利用を禁じます。
'''
HWP = '''한글에만 들어가는 추가 기능입니다.

이미 한글판을 추가했다면: 한글을 모두 닫고, 쓰던 한글판 폴더에 이 폴더의 파일을 덮어쓰면 됩니다. 다시 추가하지 않아도 됩니다.

1. 이 폴더를 지우지 않을 곳에 둡니다. 추가한 뒤에는 옮기거나 지우지 마세요.
2. 한글 위쪽 [도구] 옆 작은 화살표(v) > [COM 추가 기능 설정]
   예전에 등록한 것이 목록에 있으면 골라서 빨간 X로 지웁니다.
3. [+] 를 누르고 이렇게 넣습니다.
   이름: 한글 따라하기
   파일 선택: 폴더 그림을 눌러 이 폴더의 HwpCoachAddon.dll 선택
   64비트 한글이면 HwpCoachAddon64.dll 을 고르세요. [따라하기] 탭이 안 생기면 다른 하나로 바꿔 보세요.
   추가 기능 종류: 처음에 골라져 있는 [한글 추가 기능] 그대로
   [등록] > [설정]
4. 한글을 껐다 켜면 위쪽에 [따라하기] 탭이 생깁니다.

"인터넷에서 받은 파일이라..." 창이 나오면 [예]를 누르면 됩니다.

빼기: 같은 창에서 골라 빨간 X
'''
txt = lambda s: ('\ufeff' + s.replace('\n', '\r\n')).encode('utf-8')
R = 'OfficeCoach_Addins/'
with zipfile.ZipFile('build/dist/OfficeCoachAddins.zip', 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr(R + 'README.txt', txt(first.format(v=V)))
    def put(src, dst):
        [z.write(os.path.join(d, f), dst + os.path.relpath(os.path.join(d, f), src)) for d, _, fs in sorted(os.walk(src)) for f in sorted(fs)]
    for g, d in G.items():
        for k in ('Excel', 'Word', 'PowerPoint'):
            n, j = KO[k] if g == 'ko' else (k, ''); b = R + d['dir'] + '/' + d['sub'] % n + '/'
            put(d['ed'] + k, b); put(d['fm'] + k, b + 'forms/' + k + '/'); z.writestr(b + d['file'] % n, txt(d['text'].format(n=n, j=j, k=k)))
    b = R + '한국어/한글판/'; put('build/ed/Hwp', b); put('forms/Hwp', b + 'forms/Hwp/'); z.write('build/out/HwpCoachAddon64.dll', b + 'HwpCoachAddon64.dll'); z.writestr(b + '한글 추가하는 방법.txt', txt(HWP))
print('OfficeCoachAddins.zip')
