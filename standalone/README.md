# 독립 실행 스크립트

`allinonevmw.ps1` 의 메뉴를 하나씩 독립된 PowerShell 스크립트로 분리한 것입니다.
각 스크립트는 혼자서 동작하며, 캐시/데이터 파일은 저장소 루트의 것을 원본 메뉴와 함께 씁니다.

| 스크립트 | 원본 메뉴 | 필요 조건 |
|---|---|---|
| `vmsa-cve-by-version.ps1` | [5] VMSA Full List Download + CVE Lookup | PowerShell 7, 인터넷 (오프라인 모드는 캐시만) |

## vmsa-cve-by-version.ps1 — VMSA · CVE 버전별 보고서

```powershell
.\standalone\vmsa-cve-by-version.ps1              # 목록 갱신 + 새 CVE NVD 조회 + 보고서
.\standalone\vmsa-cve-by-version.ps1 -Offline -Open   # 인터넷 없이 캐시로 보고서만 만들고 열기
.\standalone\vmsa-cve-by-version.ps1 -NvdApiKey <키> -MaxCveLookups 300
```

PowerCLI 나 vCenter 접속은 필요 없습니다.

**결과 (`output\vmsa\`)**

- `VMSA_CVE_ByVersion_<시각>.html` — 대화형 보고서 한 파일 (데이터 내장, 인터넷 없이 열림)
- `VMSA_ByVersion_<시각>.csv` — 권고 × 제품 × 버전 한 줄씩 (엑셀 필터/피벗용)
- `VMSA_CVE_<시각>.csv` — CVE 별 NVD 정보, 영향 제품·버전, 수정 버전, 관련 VMSA
- `VMSA_CVE_ByVersion_<시각>.xlsx` — 위 두 CSV 를 시트로 (ImportExcel 모듈이 있을 때만)

**캐시** — 저장소 루트의 `VMSA_FullList_Data.json`, `CVE_Lookup_Cache.json` 을 원본 메뉴 [5] 와
같은 형식으로 읽고 씁니다. 새로 나온 권고와 새 CVE 만 받아 오므로 두 번째 실행부터는 빠릅니다.
NVD 는 API 키가 없으면 CVE 하나당 약 6초가 걸리므로, `-MaxCveLookups` 로 나눠 받을 수 있습니다
(조회하지 못한 CVE 는 보고서에 "NVD 정보 없음"으로 나오고 다음 실행 때 이어서 조회됩니다).

**보고서 화면**

- 위쪽 탭에서 제품을 고르면 왼쪽에 버전 목록이 라인별로 묶여 나옵니다 (예: 7.0 → 7.0 U3, 7.0 U2 …).
  버전마다 권고 건수와 심각도 막대가 붙고, 여러 개를 골라 볼 수 있습니다.
- 보기 세 가지: **버전별 요약**(버전마다 권고·CVE·심각도·최고 CVSS·수정 버전) / **권고문** / **CVE**.
- 심각도 칩과 검색창(VMSA·CVE·제목·수정 버전, 쉼표로 여러 개)으로 좁히고, `/` 키로 검색창에 바로 갑니다.
- CVE 를 누르면 오른쪽 패널에 NVD 설명·CVSS·영향 제품/버전·수정 버전·관련 VMSA·참고 링크가 나옵니다.
- 지금 보이는 목록을 그대로 CSV 로 받을 수 있고, 필터 상태가 주소(`#p=ESXi&v=8.0…`)에 남아 링크로 공유됩니다.

**원본 메뉴 [5] 와 다른 점**

- VMSA 보고서와 CVE 조회 보고서(HTML 2개)를 한 화면으로 합쳤습니다.
- 제품 분류: 원본 8개(ESX, vCenter, VCF, VVF, Operations, Automation, NSX, Tools) 에
  Workstation, Fusion, Horizon, Identity Manager(vIDM), Cloud Director, HCX, 기타를 더했습니다
  (원본은 8개에 안 맞는 행이 보고서에서 빠졌음).
- 버전 정리: 쉼표·`/`·`and` 로 묶인 버전을 나누고(`25H2, 26H1` → 2개), 각주 `[1]`, `Update 2` → `U2` 를 정리.
  옛 권고에서 패치 이름으로 잘못 읽힌 ESXi/vCenter 버전(`670` → `6.7`, `41` → `4.1`)을 바로잡습니다.
- VCF/VVF 번들 행: 4.x/5.x 는 번들 버전이라 vCenter·ESXi 목록에 `VCF 5.x` 로 따로 표시하고,
  9.x 는 번들 버전 = 구성요소 버전이므로 그대로(`9.1.x.x`) 넣습니다. (원본은 vCenter 버전 목록에 `5.x` 가 섞였음)
- 응답 매트릭스가 없는 옛 권고는 제목으로 제품을 추정해 "버전 미표기"로 넣고 "제목 기준" 표시를 붙입니다.
- `CVE-2024- 37085` 처럼 공백이 낀 CVE 번호를 바로잡고, NVD 캐시의 깨진 문자(`Â`, `â€™`)를 고쳐 보여줍니다.
- 카테고리별 CSV 폴더 / 카테고리별 엑셀(권고마다 블록) 대신 위의 CSV 2개 + 엑셀 1개로 정리했습니다.
