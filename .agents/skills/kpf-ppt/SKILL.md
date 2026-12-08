---
name: kpf-ppt
description: 광고주용 및 재단용 PPT의 디자인과 렌더 검사를 적용한다. PPT, 제안서, 장표, PPTX 또는 PDF 디자인을 요청할 때 사용한다.
---

# 재단 PPT

- 광고주 견적 제안서는 `ppt`의 견적·이미지 검증 절차를 따른다. 이 스킬의 `theme.json`을 표지, 제목, 카드, 비교 막대, 본문 표에 공통으로 적용한다.
- 레이아웃은 `DESIGN-SYSTEM.md`, 출력 검사는 `GATES.md`를 따른다. 외부에 주는 자료에는 재단 CI와 확인된 수치만 사용한다.
- 직접 구성하는 덱은 `templates/kpf-ppt-template.js`를 참고한다. 직접 덱을 빌드할 때는 `도구/node/node-*-win-*/node.exe`의 실제 경로를 `KPF_PPT_NODE`에 지정한다. 같은 설치 폴더의 `node_modules/npm/bin/npm-cli.js`에 `ci --prefix <kpf-ppt 폴더> --ignore-scripts`를 넘겨 템플릿 의존성을 설치한다. 설치한 Python으로 `scripts/build_ppt.py <build.js>`를 실행한다. 최종 PDF와 이미지 검수는 PowerPoint에서 한다.
