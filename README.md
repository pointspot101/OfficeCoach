# 오피스 따라하기

엑셀, 워드, 파워포인트, 한글 안에서 바로 따라 하며 배우는 추가 기능입니다. 안내자가 한 단계씩 알려 주고, 맞게 했는지 자동으로 확인합니다.

## 설치

1. [Releases](../../releases/latest)에서 `OfficeCoachSetup.exe`를 내려받습니다.
2. 엑셀, 워드, 파워포인트, 한글을 모두 닫고 실행합니다.
3. **설치하기**를 누릅니다. 컴퓨터에 있는 프로그램을 찾아 한 번에 넣습니다.
4. 프로그램을 열고 위쪽 메뉴의 **[따라하기]** 탭을 누릅니다.

관리자 권한은 필요 없습니다. 지금 로그인한 사용자에게만 설치됩니다.

### "Windows의 PC 보호" 창이 나오면

아직 많이 내려받지 않은 새 프로그램이면 나오는 안내입니다. 이 페이지에서 받은 파일이 맞는지 확인한 뒤 **추가 정보** > **실행**을 누르세요. 파일이 바뀌지 않았는지는 PowerShell에서 확인할 수 있습니다.

```powershell
Get-FileHash .\OfficeCoachSetup.exe
```

나온 값이 릴리스에 있는 `OfficeCoachSetup.exe.sha256`의 값과 같아야 합니다.

## 지우기

윈도우 **설정 > 앱**에서 **오피스 따라하기**를 제거합니다. 만든 문서와 학습 기록은 남습니다.

## 필요한 것

- Windows 10 이상
- 컴퓨터에 설치된 Microsoft Office 또는 한글. 웹용 오피스와 Mac은 지원하지 않습니다.
- 시험한 버전: Microsoft Office(Office16) 64비트, 한글 2024

한글은 메뉴 단추의 위치를 외부에 알려 주지 않아, 누를 곳을 화면에 표시하는 기능이 없습니다. 대신 아이콘과 단축키로 안내합니다.

## 개인정보

문서 내용은 컴퓨터 안에서만 확인하고 밖으로 보내지 않습니다. 학습 기록은 `%APPDATA%\OfficeCoach`에 저장됩니다.

## 직접 만들기

우분투에서 만듭니다.

```bash
sudo apt-get install -y mono-complete mingw-w64 python3
bash build_setup.sh
```

결과는 `build/dist/OfficeCoachSetup.exe`입니다.
