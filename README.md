# 콜인사이트 Streamlit Community Cloud 배포 안내

## 포함 파일

- `app.py`: Streamlit 애플리케이션
- `requirements.txt`: 필요한 Python 패키지
- `dropzone/index.html`: 화면 전체 파일 끌어다 놓기 구성요소
- `jobs.json`: 현재 저장된 업무와 기준 스크립트의 초기값
- `samples/`: 앱에서 선택해 불러올 수 있는 MP3 샘플 2개
- `.gitignore`: API 키와 로컬 실행 파일 제외 설정

`jobs.json`에는 기존 업무 및 스크립트가 포함되어 있습니다. GitHub 저장소를 공개하면 해당 내용도 공개될 수 있으므로 저장소 공개 범위를 확인하세요. 요청하신 샘플 녹음 2개가 포함되어 있으며 `.env`, 가상환경은 포함하지 않았습니다. GitHub 저장소에 이 폴더를 올리면 샘플 MP3도 함께 올라가므로 공개 범위를 확인하세요.

## 배포 방법

1. 이 폴더의 파일과 `dropzone` 폴더를 GitHub 저장소에 올립니다. `.gitignore`도 함께 포함하세요. API 키는 파일이나 GitHub에 올리지 마세요.
2. Streamlit Community Cloud에서 **Create app**을 선택하고 해당 저장소와 브랜치, 앱 파일 경로 `app.py`를 지정합니다. 폴더를 저장소 하위 폴더에 올렸다면 그 경로를 포함합니다.
3. **Advanced settings → Secrets**에 아래 형식으로 실제 API 키를 입력하고 저장합니다.

   ```toml
   OPENAI_API_KEY = "발급받은_API_키"
   ```

4. 앱을 배포합니다. 배포 화면에서 Python 3.12를 선택해 테스트한 환경과 맞출 수 있습니다.

## 데이터와 이용 범위

- 앱은 서버의 `jobs.json`에 업무와 스크립트 변경사항을 저장합니다. Streamlit Community Cloud의 로컬 파일 저장은 영구 보관이 보장되지 않으므로 변경사항이 사라질 수 있습니다. 중요한 스크립트는 다운로드하여 별도로 보관하고, 영구 저장이 필요하면 외부 데이터베이스 연동이 필요합니다.
- 배포 후 파일 변경사항은 GitHub의 `jobs.json`에 자동으로 반영되지 않습니다. 이 파일은 배포 시 불러오는 초기값입니다.
- 업무 기준은 서버 파일을 공유합니다. 이 앱에는 사용자별 로그인이나 수정 권한 분리 기능이 없습니다. 실제 상담 데이터 사용 전 앱의 접근 범위와 개인정보 처리 방식을 확인하세요.
- 앱의 녹취 업로드 탭에서 샘플 녹음을 선택하고 **선택한 샘플 추가**를 누르면 파일이 등록됩니다. 분석 버튼을 누르기 전까지 API로 전송되지 않습니다.
- 통화 녹음 및 녹취는 분석을 위해 OpenAI API로 전송되며 사용 요금이 발생할 수 있습니다. 분석 결과는 브라우저 세션에 보관되므로 필요한 결과는 내려받으세요.
- 현재 버전은 PDF 대시보드와 자동 화자 구분·발언별 타임스탬프를 제공하지 않습니다.

Streamlit 공식 안내: https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy
