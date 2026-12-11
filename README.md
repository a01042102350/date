# 노트북(새 PC)에서 처음 한 번만

1. 키보드 **윈도우 키** → `powershell` 입력 → **Windows PowerShell** 클릭
2. 아래 회색 상자에 마우스를 올리면 오른쪽 위에 **복사 버튼**이 나옵니다 → 누르기 → PowerShell 창에서 **Ctrl+V** (안 되면 마우스 오른쪽 클릭) → **Enter**

```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force; [Net.ServicePointManager]::SecurityProtocol='Tls12'; iwr 'https://raw.githubusercontent.com/a01042102350/date/main/PC%EB%B0%B1%EC%97%85_C_ai/%EB%8F%84%EA%B5%AC/%EC%83%88PC_%EC%84%A4%EC%B9%98/%EC%83%88PC_%EC%84%A4%EC%B9%98.ps1' -OutFile "$env:TEMP\setup_pc.ps1" -UseBasicParsing; & "$env:TEMP\setup_pc.ps1"
```

3. 중간에 뜨는 창
   - "이 앱이 디바이스를 변경하도록 허용하시겠어요?" → **예**
   - GitHub 로그인 창 → **Sign in with your browser** → 로그인 → 초록 **Authorize** 버튼
4. **설치 끝** 이 나오면 끝 (자료가 1GB쯤이라 10~30분 걸릴 수 있음)
5. **Visual Studio Code** → 파일 → 폴더 열기 → `C:\ai` → Claude 로그인

그다음부터는 10분마다 데스크탑과 자동으로 맞춰집니다. 바로 맞추려면 바탕화면 **지금 동기화** 아이콘.

자세한 안내: [PC백업_C_ai/도구/새PC_설치/설치방법.txt](PC%EB%B0%B1%EC%97%85_C_ai/%EB%8F%84%EA%B5%AC/%EC%83%88PC_%EC%84%A4%EC%B9%98/%EC%84%A4%EC%B9%98%EB%B0%A9%EB%B2%95.txt)