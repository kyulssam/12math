# 하나둘 수학 — 작업 원칙

발달장애 학생을 위한 기본교육과정 수학 놀이 웹앱이다. 한 파일(`index.html`)로 되어 있고, 피드백 메일만 `feedback/Code.gs`(Google Apps Script)를 쓴다.

## 개인정보 원칙 (반드시 지킴)

- **학생 이름, 별명, 점수, 학습 결과를 저장하거나 전송하는 기능은 만들지 않는다.**
- 기기(localStorage)에 남겨도 되는 것은 선생님 설정, 마지막으로 본 단계·탭, 피드백 작성자 이름뿐이다.
- 별 개수, 진행 표시, 단계별 도움은 놀이 중 화면에서만 쓰고 저장하지 않는다.
- 피드백은 선생님이 쓴 글과 놀이 단계·기기 종류만 메일로 보낸다. 시트·드라이브에 저장하지 않는다. 받는 메일 주소는 `feedback/Code.gs`의 `FEEDBACK_TO`(mrssam@naver.com)이고, 스크립트 속성 `FEEDBACK_TO`가 있으면 그것을 먼저 쓴다.
- 앱이 시작될 때 예전 버전이 남긴 `hanadul-results`, `hanadul-rec`, `hdlog`, `hdlog-q`, `hdlog-guide`를 지운다.

## 배포

- GitHub Pages: https://kyulssam.github.io/12math/
- Vercel: https://hanadul-math.vercel.app/ (저장소 루트 배포)
