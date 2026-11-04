# 아임웹 상품수정기

아임웹(imweb) 쇼핑몰 상품의 **상세페이지 설명 · 상품명 · 썸네일**을 한 개 또는 여러 개씩 한꺼번에 수정하는 Windows용 프로그램입니다 (Python + Tkinter).

- 한국 · 미국 · 일본 · B2B 등 여러 마켓(언어 버전) 지원
- 상세페이지 일괄 수정(찾아서 바꾸기 규칙), 변경 전후 비교
- 썸네일 개별/일괄 교체 (엑셀 매칭표 사용)
- 적용 전 자동 백업, 작업 단위 되돌리기

## 폴더 구조

```
@코드/                                   프로그램 코드
  imweb_gui.py                           화면(메인 실행 파일)
  imweb_api.py                           아임웹 v2 API 연결
  imweb_openapi.py                       아임웹 새 OpenAPI 연결
  imweb_paths.py                         파일·데이터 위치
@프로그램 데이터(백업·캐시·사용방법)/manual/   사용방법(HTML)과 화면 그림
다른PC_설치/                             설치 파일(exe) 만드는 스크립트 (PyInstaller + Inno Setup)
상품수정기 실행.vbs                       개발용 실행 (콘솔 창 없이)
```

## 실행 방법

1. Python 3 설치
2. 패키지 설치
   ```
   pip install -r @코드/requirements.txt pillow
   ```
3. 실행
   ```
   python "@코드/imweb_gui.py"
   ```
   또는 `상품수정기 실행.vbs` 더블 클릭

## API 키 설정 (처음 한 번)

**API 키는 이 저장소에 들어 있지 않습니다.** 프로그램 오른쪽 위 **[몰 설정…]** 에서 아임웹 API Key / Secret Key를 입력하면
프로그램 폴더에 `아임웹_*_API Key.txt` 파일이 만들어집니다. 이 파일은 `.gitignore`로 제외되어 있으니 **절대 커밋하지 마세요.**

## 설치 파일 만들기

`다른PC_설치/2_관리자용_설치파일_다시만들기/설치파일_다시만들기.bat` 실행 (Python, Inno Setup 6 필요).
자세한 내용은 `다른PC_설치/읽어주세요.txt` 참고.
