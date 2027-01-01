#!/bin/bash
# 다른 언어판 추가 기능. bash build_lang.sh en  ->  build/ed_en/{Excel,Word,PowerPoint}
set -e; cd "$(dirname "$0")"; export LC_ALL=C.UTF-8; G=$1; python3 lang/make.py $G
R="-r:System.Drawing -r:System.Windows.Forms -r:System.Xml"; IMG="-resource:res/guide-jung.png,guide-jung.png -resource:res/guide-an.png,guide-an.png"
python3 lang/shim.py $G; for x in "Excel EXCEL 2" "Word WORD 3" "PowerPoint PPT 4"; do set -- $x; D=build/ed_$G/$1; rm -rf $D; mkdir -p $D
  mcs -sdk:4.6-api -optimize+ -codepage:utf8 -nowarn:1591,0649,0108,0414,1717,0162,0219 -define:$2 -t:library -out:$D/OfficeCoach$1.dll build/src_$G/*.cs $R $IMG
  for a in "x86_64 64" "i686 32"; do set -- $1 $2 $3 $a; $4-w64-mingw32-g++ -O2 -s -shared -static -Ishim -DAPP=$1 -DNAME=$1 -DNO=$3 -o $D/$1Coach$5.dll build/shim_$G.cpp shim/s.def -lole32 -loleaut32 -luuid; done; done
