# SourceToDoc — 프로젝트 지침

C++ 소스 코드를 분석하여 SDD(소프트웨어 상세 설계) 문서를 자동 생성하는 도구.

---

## 프로젝트 구조

```
SourceToDoc/
├── source_to_doc.py        # 핵심 엔진 (파싱 + 문서 생성 + CLI)
├── source_to_doc_gui.py    # tkinter GUI (source_to_doc.py 를 import해서 사용)
├── CLAUDE.md               # 이 파일 (프로젝트 지침)
└── SourceToDoc_Plan/
    ├── CSCI구조.xlsx        # CSCI > CSC > CSU > 요구사항식별자 구조 정의
    ├── sdd_template.doc    # Word 문서 기본 스타일 템플릿 (원본)
    ├── sdd_template.docx   # 위 파일을 Word COM으로 변환한 것 (gitignore)
    ├── MakeSDD 사용시 참조하는 코드주석 정리.xls  # 주석 규칙 설명
    ├── CTester.doc         # 샘플 출력 문서 (원본)
    └── TestProject/        # 테스트용 C++ 소스
        └── test/
            ├── CTester.h
            └── CTester.cpp
```

---

## 실행 방법

### GUI 실행
```
py source_to_doc_gui.py
```

### CLI 실행
```
py source_to_doc.py <프로젝트_소스_폴더> [--csci-name CSCI명] [--output-dir 출력폴더]
```

예시:
```
py source_to_doc.py SourceToDoc_Plan\TestProject --csci-name MyCSCI
```

---

## 의존성 설치

```
py -m pip install openpyxl xlrd python-docx
```

Python 런처(`py`) 사용 — Windows에서 `python` 대신 `py` 명령 사용.

---

## 핵심 처리 흐름 (`run_generation`)

```
1단계  CSCI 구조 파싱      CSCI구조.xlsx → {req_id: (csci, csc, csu)} 매핑
2단계  소스 파일 스캔      프로젝트 폴더 하위 *.h 파일 + 동명 *.cpp 탐색
3단계  파싱 및 CSU 배정   헤더·소스 주석에서 요구사항식별자 추출 → CSU 결정
4단계  폴더 구조 생성     모든 CSU 폴더 생성 (파일 없어도)
5단계  클래스 SDD 생성    클래스별 {ClassName}_{YYYYMMDD}.docx
6단계  CSU 목록 문서 생성 CSU별 {CSU명}_CSU_{YYYYMMDD}.docx
```

---

## 제약 사항 (확정 규칙)

1. **Default 폴더**: 요구사항식별자 주석이 없거나 CSCI 구조에 없는 파일은
   `output/{CSCI}/Default/` 에 저장.
2. **빈 CSU 폴더**: CSCI 구조에 정의된 모든 CSU는 파일이 없어도 폴더 생성.
3. **CSU 목록 문서**: 각 CSU 폴더에 `{CSU명}_CSU_{날짜}.docx` 생성.
   파일이 없는 빈 CSU도 "(해당 없음)" 행이 포함된 목록 문서 생성.

---

## 출력 폴더 구조

```
output/
└── {CSCI명}/
    ├── {CSC명}/
    │   ├── {CSU명}/
    │   │   ├── {ClassName}_{YYYYMMDD}.docx   ← 클래스 SDD
    │   │   └── {CSU명}_CSU_{YYYYMMDD}.docx   ← CSU 파일 목록
    │   └── ...
    └── Default/                               ← 매핑 불가 파일
        ├── {ClassName}_{YYYYMMDD}.docx
        └── Default_CSU_{YYYYMMDD}.docx
```

---

## C++ 주석 규칙 (소스 파싱 기준)

### 파일 헤더 태그
```cpp
//@[SSD-000-0]       // 문서 식별자
//@[프로젝트명]      // 프로젝트/CSCI 이름
```

### 함수 주석 블록 (`//#[ ignore ... //#]`)
```cpp
//#[ ignore
//**********************************************
// 요구사항식별자: D-SFR-001          ← CSU 매핑 키
// 파일명        : ClassName.cpp
// 함수명        : FunctionName
// 설명          : 함수 기능 설명
// 입력값        : [IN] param : 설명
// 리턴값        : 반환값 설명
// 비고          :
//**********************************************
//#]
```

### 함수 본문 처리 주석
```cpp
ReturnType ClassName::FunctionName(...) {
    /**
    처리 내용 설명 (문서의 "처리" 항목으로 추출됨)
    **/
}
```

---

## 생성 문서 구조 (클래스 SDD)

| 섹션 | 내용 |
|------|------|
| 제목 | `{ClassName} 클래스` |
| 표 1 | 클래스 변수/함수 목록 (구분/형식/이름/기능) |
| 표 2~N | 함수별 상세 (기능/함수명/소스파일명/입력/출력/처리) |
| 마지막 표 | MakeSDD 함수산출 결과 (Header·Cpp 함수 개수) |

---

## Word 스타일 매핑

| 용도 | 스타일명 |
|------|----------|
| 클래스/섹션 제목 | `02_본문_항목제목5` |
| 함수 소제목 | `02_본문_항목제목6` |
| 표 캡션 | `04_도표그림_제목` |
| 표 헤더 셀 | `05_도표내용_항목제목` (회색 배경 D6D6D6) |
| 표 내용 셀 | `06_도표내용_본문` |
| 본문 텍스트 | `03_본문_내용` |

---

## 초기 설정 (최초 실행 시)

`sdd_template.docx` 파일이 없으면 Word COM으로 변환 필요:
```powershell
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Open("$PWD\SourceToDoc_Plan\sdd_template.doc")
$doc.SaveAs2("$PWD\SourceToDoc_Plan\sdd_template.docx", 16)
$doc.Close(); $word.Quit()
```

---

## CSCI 이름 설정 방법

Excel 파일(`CSCI구조.xlsx`)의 A1 셀에 CSCI 이름을 입력하거나,
실행 시 `--csci-name` 옵션으로 지정.
미지정 시 Excel 시트 이름(기본값: `Sheet1`)을 사용.

---

## 향후 개선 예정 사항

- [ ] CSCI 이름을 Excel A1 셀에서 자동 인식
- [ ] 여러 클래스가 한 헤더에 있을 때 각각 별도 문서 생성 확인
- [ ] 생성된 .docx → .doc 역변환 옵션
- [ ] 진행률 표시 (전체 파일 수 대비 완료 수)
