# Agents' Document Class

[한국어](README.md) | English | [日本語](README.ja.md)

Practice Excel, Word and PowerPoint step by step, inside the real programs. Your guide tells you where to click and what to type, then checks whether you did it right. It includes 34 basic lessons and 36 document lessons such as a quotation, an invoice, meeting minutes and a resume.

## Install

Choose **one** of the two. All files are on the [Releases](../../releases/latest) page.

### Option 1. Installer (recommended)

1. Download `OfficeCoachSetup.exe`.
2. Close Excel, Word and PowerPoint, then run it.
3. Choose **English** at the top and click **Install**.
4. Open a program and click the **Coach** tab on the ribbon.

No administrator rights are needed. It is installed only for the current user.

### Option 2. Add the add-in yourself

1. Download `OfficeCoachAddins.zip` and extract it somewhere permanent.
2. Open the `English` folder, then the folder for your program.
3. Follow the text file inside. In short: **File > Options > Add-ins > Manage: COM Add-ins > Go > Add**, then choose `ExcelCoach64.dll` (or `ExcelCoach32.dll` for 32-bit Office).

Do not move or delete the folder afterwards.

### If "Windows protected your PC" appears

This appears because the program is new and unsigned. Check that the file came from this page and that its hash matches `SHA256.txt`, then click **More info > Run anyway**.

```powershell
Get-FileHash .\OfficeCoachSetup.exe
```

## Change the language

Run the installer again, choose a language at the top and install. Your progress is kept. The on-screen pointer appears only when Office uses the same display language.

## Voices

The Info Agent and the Security Agent read the steps aloud in English, Japanese and Korean. The voices are built in, so you do not need to install a voice or connect to the internet. They are **AI-generated** and are not recordings of a real person.

- English and Japanese: [Kokoro-82M](https://huggingface.co/hexgrad/Kokoro-82M) (Apache 2.0)
- Korean: [Supertonic 3](https://huggingface.co/Supertone/supertonic-3) (OpenRAIL-M)

## Uninstall

- **Option 1**: Windows **Settings > Apps**, then uninstall **Agents' Document Class**.
- **Option 2**: clear the check box in the add-ins window or click **Remove**.

Your documents and progress are kept.

## Requirements

- Windows 10 or later
- Desktop Microsoft Office. Office for the web and Mac are not supported.
- The English edition passed automated lesson tests but has not yet been tried on an English copy of Office. Please report a wrong button name in [Issues](../../issues).

## Privacy

Your document is checked on your PC only and is never sent anywhere. [Privacy policy](PRIVACY.md)

## Copyright

© 2026 Pointspot101. The characters and artwork may not be copied, modified, redistributed or used commercially without permission. Microsoft, Excel, Word and PowerPoint are trademarks of the Microsoft group of companies. This program is not affiliated with Microsoft.
