ROOT=(__import__('os').path.dirname(__import__('os').path.dirname(__import__('os').path.abspath(__file__)))+'/')
import sys
i=0 if sys.argv[1]=='en' else 1; s=open(ROOT+'shim/shim.cpp',encoding='utf8').read()
for k,v in sorted({' 따라하기':(' Coach',' 練習ガイド'),
'같은 폴더에 필요한 파일이 없습니다.\\n압축을 먼저 모두 푼 뒤, 푼 폴더 안의 파일을 골라 주세요.':('A required file is missing from this folder.\\nExtract the whole zip file first, then choose the file inside the extracted folder.','同じフォルダーに必要なファイルがありません。\\n先に zip をすべて展開してから、展開したフォルダーの中のファイルを選んでください。'),
'인터넷에서 받은 파일이라 윈도우가 막아 둔 상태입니다.\\n\\n직접 받은 파일이 맞으면 [예]를 누르세요.\\n이 폴더에 있는 따라하기 파일만 차단을 풀고 계속합니다.':('Windows has blocked this file because it came from the internet.\\n\\nIf you downloaded it yourself, click [Yes].\\nOnly the Coach files in this folder will be unblocked.','インターネットから入手したファイルのため、Windows がブロックしています。\\n\\n自分でダウンロードしたものなら [はい] を押してください。\\nこのフォルダーの練習ガイドのファイルだけブロックを解除して続けます。'),
'차단을 풀지 못했습니다.\\n폴더를 바탕 화면이나 문서 폴더로 옮긴 뒤 다시 추가해 주세요.':('The file could not be unblocked.\\nMove the folder to your Desktop or Documents and add it again.','ブロックを解除できませんでした。\\nフォルダーをデスクトップかドキュメントに移してから、もう一度追加してください。'),
'정보원과 안보원이 옆에서 한 단계씩 알려 주는 실습':('Step-by-step practice with two guides beside your document','2人の案内役が横で1つずつ教える練習')}.items(),key=lambda x:-len(x[0])):
    assert k in s,k; s=s.replace(k,v[i])
open(ROOT+'build/shim_%s.cpp'%sys.argv[1],'w',encoding='utf8').write(s)
