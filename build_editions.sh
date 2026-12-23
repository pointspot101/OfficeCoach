#!/bin/bash
# 프로그램별 추가 기능 네 가지를 만든다. 결과는 build/ed/{Excel,Word,PowerPoint,Hwp}
set -e; cd "$(dirname "$0")"; export LC_ALL=C.UTF-8
R="-r:System.Drawing -r:System.Windows.Forms -r:System.Xml"; IMG="-resource:res/guide-jung.png,guide-jung.png -resource:res/guide-an.png,guide-an.png"; O="-sdk:4.6-api -optimize+ -codepage:utf8 -nowarn:1591,0649,0108,0414"
one(){ # 이름 정의 화면이름 번호
  D=build/ed/$1; mkdir -p $D; mcs $O -define:$2 -t:library -out:$D/OfficeCoach$1.dll src/*.cs $R $IMG
  for a in "x86_64 64" "i686 32"; do set -- $1 $2 $3 $4 $a; $5-w64-mingw32-g++ -O2 -s -shared -static -DAPP=$1 -DNAME=$3 -DNO=$4 -o $D/$1Coach$6.dll shim/shim.cpp shim/s.def -lole32 -loleaut32 -luuid; done; }
one Excel EXCEL 엑셀 2; one Word WORD 워드 3; one PowerPoint PPT 파워포인트 4
mkdir -p build/ed/Hwp; mcs $O -define:HWP -t:winexe -main:OfficeCoach.Program -win32res:build/out/app.res -out:build/ed/Hwp/HwpCoach.exe src/*.cs $R $IMG; (cd addon && i686-w64-mingw32-windres a.rc ../build/a_i686.o) && i686-w64-mingw32-g++ -O2 -s -shared -static -o build/ed/Hwp/HwpCoachAddon.dll addon/addon.cpp build/a_i686.o addon/a.def -lole32 -loleaut32 -luuid -lgdi32
