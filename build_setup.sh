#!/bin/bash
# 네 가지 판을 만들고 설치 파일 하나로 묶는다. 결과: build/dist/OfficeCoachSetup.exe
set -e; cd "$(dirname "$0")"; export LC_ALL=C.UTF-8; mkdir -p build/out build/dist
(cd setup && i686-w64-mingw32-windres app.rc -O res -o ../build/out/app.res)
bash build_editions.sh
(cd addon && x86_64-w64-mingw32-windres a.rc ../build/a_x86_64.o); x86_64-w64-mingw32-g++ -O2 -s -shared -static -o build/out/HwpCoachAddon64.dll addon/addon.cpp build/a_x86_64.o addon/a.def -lole32 -loleaut32 -luuid -lgdi32
python3 - <<'P'
import os, zipfile
with zipfile.ZipFile('build/out/payload.zip', 'w', zipfile.ZIP_DEFLATED) as z:
    for k in ('Excel', 'Word', 'PowerPoint', 'Hwp'):
        for f in sorted(os.listdir('build/ed/' + k)): z.write('build/ed/' + k + '/' + f, k + '/' + f.replace('HwpCoachAddon', 'HwpCoachAddon32'))
        for f in sorted(os.listdir('forms/' + k)): z.write('forms/' + k + '/' + f, k + '/forms/' + k + '/' + f)
    z.write('build/out/HwpCoachAddon64.dll', 'Hwp/HwpCoachAddon64.dll')
P
mcs -sdk:4.6-api -optimize+ -codepage:utf8 -t:winexe -win32res:build/out/app.res -out:build/dist/OfficeCoachSetup.exe setup/Setup.cs -r:System.Drawing -r:System.Windows.Forms -r:System.IO.Compression -resource:build/out/payload.zip,payload.zip
(cd build/dist && sha256sum OfficeCoachSetup.exe > OfficeCoachSetup.exe.sha256)
