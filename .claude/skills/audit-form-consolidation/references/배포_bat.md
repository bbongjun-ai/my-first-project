# 담당자·비서용 배포 bat 만들기 (CP949 + CRLF)

코드 없이 쓰게 하려면 아래 두 bat을 `취합엔진.py`와 같은 폴더에 둔다.
반드시 **CP949 인코딩 + CRLF 줄바꿈**으로 저장한다(UTF-8이면 한글 깨짐).
`if ( )` 블록 대신 `goto` 라벨 구조를 써서 괄호 문제를 원천 차단한다.

## 설치.bat
```bat
@echo off
title 취합도구 - 설치
echo 처음 한 번만 실행하면 됩니다.
set "PYCMD=py"
where py >nul 2>nul
if errorlevel 1 set "PYCMD=python"
where %PYCMD% >nul 2>nul
if errorlevel 1 goto nopy
%PYCMD% -m pip install --upgrade pip
%PYCMD% -m pip install openpyxl
echo 설치 완료! 이제 폴더를 '취합실행' 아이콘 위로 드래그하세요.
pause
exit /b
:nopy
echo [오류] 파이썬 py 또는 python 을 찾을 수 없습니다.
pause
exit /b
```

## 취합실행(폴더를 여기에 드래그).bat
```bat
@echo off
title 기준 양식 회신 취합
cd /d "%~dp0"
if "%~1"=="" goto usage
set "PYCMD=py"
where py >nul 2>nul
if errorlevel 1 set "PYCMD=python"
where %PYCMD% >nul 2>nul
if errorlevel 1 goto nopy
%PYCMD% "%~dp0취합엔진.py" %*
echo.
echo [끝] 아무 키나 누르면 닫힙니다.
pause >nul
exit /b
:nopy
echo [오류] 파이썬 py 또는 python 을 찾을 수 없습니다. 설치.bat 을 먼저 실행하세요.
pause
exit /b
:usage
echo 기준파일과 회신파일들이 든 폴더를 이 아이콘 위로 끌어다 놓으세요.
echo 기준파일 이름에 '기준' 또는 '서식'을 넣어두세요.  예: 기준_출장비신청.xlsx
pause
exit /b
```

## 리눅스/맥에서 이 bat을 생성할 때 (인코딩 변환)
```bash
iconv -f UTF-8 -t CP949 원본.bat | sed 's/$/\r/' > 배포용.bat
```
저장 후 반드시 `echo` 줄에 닫는 괄호 `)`가 없는지 확인한다.
