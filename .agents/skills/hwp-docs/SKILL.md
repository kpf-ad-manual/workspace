---
name: hwp-docs
description: 광고 업무의 HWP·HWPX·PDF·오피스 문서를 kordoc으로 읽고 스캔 OCR·표·양식을 다룬다. 원본 보존이 필요한 한글 양식 편집과 검증에도 사용한다.
---

# 한글·PDF·오피스 문서

- kordoc의 `parse_document`로 본문, `parse_table`로 표, `parse_form`으로 양식 칸을 읽는다. 빈 글층이나 이미지 본문은 kordoc OCR로 다시 읽는다. OCR로 판독한 날짜·금액과 표의 병합 칸은 원본에서 대조한다.
- 양식은 kordoc `fill_form`의 `hwpx-preserve`로 사본에 채운다. 채운 칸과 중복·미일치 칸을 확인한다. HWP는 kordoc으로 읽고 편집이 필요하면 HWPX 사본을 확보한다. 한컴을 자동으로 띄우지 않는다.
- HWPX 본문을 편집할 때는 사본 안의 `Contents/section0.xml`만 교체한다. 파일 구성과 순서를 유지하고 첫 `mimetype`은 무압축으로 둔다. 편집한 문단의 오래된 `linesegarray`를 제거하고, 빈 텍스트 노드를 늘리지 않는다. XML과 ZIP을 검증한 뒤 PDF로 페이지 흐름과 잘린 글자를 확인한다. 화면 확인을 할 수 없으면 상태를 알린다.
