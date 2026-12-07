# USD/KRW 환율 대시보드

원/달러 환율(3년 평균·괴리율), 미국채 10년물 금리, 한국·미국 M2 증가율을 10년치까지 보여 주는 대시보드입니다.

- **폰/웹:** GitHub Actions가 매일 08:17, 평일 18:47(한국 시간)에 데이터를 받아 GitHub Pages에 올립니다.
- **즉시 갱신:** Actions 탭 → `대시보드 갱신` → `Run workflow`
- **한국 M2:** Settings → Secrets and variables → Actions 에 `ECOS_KEY`(한국은행 ECOS 인증키) 추가
- **KRX 금시세:** 같은 곳에 `DATAGO_KEY`(공공데이터포털 일반 인증키) 추가
- **미국 M2가 자주 실패하면:** 같은 곳에 `FRED_KEY` 추가 (선택)

## 데이터 출처
- 환율: 유럽중앙은행(ECB) 고시환율 · Frankfurter API
- 미국채 10년물: 미 재무부 / FRED DGS10
- 금: COMEX 금 선물(GC=F) · Yahoo Finance / KRX 금시장 · 금융위원회 일반상품시세정보
- M2: 한국은행 ECOS 161Y005(평잔·계절조정), 미국 연준 H.6 · FRED M2SL

## PC(윈도우)에서 실행
`windows` 폴더의 파일과 `usdkrw_avg.py`를 같은 폴더에 두고 `바로가기만들기.bat`을 한 번 실행하세요.
