#!/bin/bash
# 네 가지 판을 만들고 설치 파일 하나로 묶는다. 결과: build/dist/OfficeCoachSetup.exe
set -e; cd "$(dirname "$0")"; export LC_ALL=C.UTF-8; mkdir -p build/out build/dist
(cd setup && i686-w64-mingw32-windres app.rc -O res -o ../build/out/app.res)
bash build_editions.sh; bash build_lang.sh en; bash build_lang.sh ja; python3 voice/place.py
(cd addon && x86_64-w64-mingw32-windres a.rc ../build/a_x86_64.o); x86_64-w64-mingw32-g++ -O2 -s -shared -static -o build/out/HwpCoachAddon64.dll addon/addon.cpp build/a_x86_64.o addon/a.def -lole32 -loleaut32 -luuid -lgdi32
python3 - <<'P'
import os, zipfile
with zipfile.ZipFile('build/out/payload.zip', 'w', zipfile.ZIP_DEFLATED) as z:
    for g,ed,fm,ks in (('ko','build/ed/','forms/',('Excel','Word','PowerPoint','Hwp')),('en','build/ed_en/','lang/forms/en/',('Excel','Word','PowerPoint')),('ja','build/ed_ja/','lang/forms/ja/',('Excel','Word','PowerPoint'))):
        for k in ks:
            for d, _, fs in sorted(os.walk(ed + k)):
                for f in sorted(fs): z.write(d + '/' + f, g + '/' + k + d[len(ed + k):] + '/' + f.replace('HwpCoachAddon', 'HwpCoachAddon32'))
            for f in sorted(os.listdir(fm + k)): z.write(fm + k + '/' + f, g + '/' + k + '/forms/' + k + '/' + f)
    z.write('build/out/HwpCoachAddon64.dll', 'ko/Hwp/HwpCoachAddon64.dll')
P
mcs -sdk:4.6-api -optimize+ -codepage:utf8 -t:winexe -win32res:build/out/app.res -out:build/dist/OfficeCoachSetup.exe setup/Setup.cs -r:System.Drawing -r:System.Windows.Forms -r:System.IO.Compression -resource:build/out/payload.zip,payload.zip
python3 setup/addins.py; (cd build/dist && sha256sum OfficeCoachSetup.exe OfficeCoachAddins.zip > SHA256.txt)
