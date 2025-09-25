# File Translator Deployment Guide

이 문서는 Synology NAS와 같은 Docker 지원 환경에서 File Translator 웹 서비스를 배포하는 방법을 설명합니다.

## 1. 사전 준비
- Docker 및 Docker Compose 플러그인이 활성화된 Synology NAS (DSM 7.x 기준)
- Git 저장소에서 `Release_250925_V1.0.0` 브랜치를 체크아웃한 소스 코드
- NAS에 SSH 접속 권한 또는 File Station을 통한 파일 업로드 권한

## 2. 디렉터리 구조
```
FileTranslator/
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
├── app.py
├── translate_server.py
├── config.js
├── index.html
├── script.js
├── tmp/                # 임시 파일 (컨테이너/호스트 볼륨)
└── translated/         # 번역 결과 보관 (컨테이너/호스트 볼륨)
```

`tmp/`와 `translated/` 디렉터리는 Docker Compose에서 호스트 볼륨으로 마운트되어 번역 데이터가 컨테이너 재시작 후에도 유지됩니다.

## 3. 구성 요소
- **Dockerfile** : Python 3.11-slim 이미지를 기반으로 앱을 실행합니다. 기본적으로 Flask 번역 서버(5001)와 정적 파일 서버(8000)를 동시에 실행합니다.
- **docker-compose.yml** : 단일 서비스 `file-translator`를 정의하고 필요한 포트 및 볼륨을 노출합니다.
- **config.js** : 프론트엔드에서 API 서버 주소를 자동 감지합니다. 필요 시 `window.FILE_TRANSLATOR_API_BASE` 전역 변수를 수정하여 원하는 API 엔드포인트를 지정할 수 있습니다.

## 4. 배포 절차
1. Synology NAS에 소스 코드를 업로드하거나 `git clone`으로 가져옵니다.
2. NAS 터미널(SSH)에서 프로젝트 디렉터리로 이동합니다.
3. 다음 명령으로 이미지를 빌드하고 컨테이너를 실행합니다.
   ```bash
   docker compose up -d
   ```
4. 처음 실행 후 컨테이너 로그를 확인하여 정상 기동을 검증합니다.
   ```bash
   docker compose logs -f
   ```
5. 브라우저에서 `http://<NAS-IP>:8000`에 접속하여 UI가 열리는지 확인합니다. 파일 업로드/번역/다운로드가 정상 작동하면 배포가 완료된 것입니다.

## 5. 환경 변수
| 변수 | 기본값 | 설명 |
|------|--------|------|
| `HEADLESS` | `true` | 컨테이너 내에서 브라우저를 열지 않도록 설정합니다. |
| `TRANSLATE_HOST` | `0.0.0.0` | Flask 번역 서버 바인딩 주소 |
| `TRANSLATE_PORT` | `5001` | Flask 번역 서버 포트 |
| `WEB_HOST` | `0.0.0.0` | 정적 파일 서버 바인딩 주소 |
| `WEB_PORT` | `8000` | 정적 파일 서버 포트 |
| `OUTPUT_DIR` | `/app/translated` | 번역된 결과 파일 저장 경로 |
| `STORAGE_ROOT` | `/app` | 임시 및 결과 파일 기본 루트 |

필요하다면 `docker-compose.yml` 내 `environment` 섹션을 수정하여 포트나 저장 경로를 원하는 값으로 변경할 수 있습니다.

## 6. 업데이트/롤백
- 업데이트 시 Git에서 최신 변경 사항을 가져온 후 `docker compose build --no-cache`와 `docker compose up -d`를 실행하면 새 이미지가 적용됩니다.
- 롤백이 필요할 경우 Git에서 이전 태그/커밋을 체크아웃한 뒤 동일한 방법으로 이미지를 다시 빌드하면 됩니다.

## 7. 백업
- `tmp/` 디렉터리는 일시적인 업로드/백업 파일을 저장하므로 주기적으로 정리할 수 있습니다.
- 최종 결과물은 `translated/`에 저장되며, 필요 시 Synology의 `Hyper Backup` 또는 `Snapshot` 기능을 이용해 백업할 수 있습니다.

## 8. 문제 해결
- 8000/5001 포트가 이미 사용 중이라면 `docker-compose.yml`의 `ports` 매핑을 다른 포트로 변경하세요.
- 번역 결과 다운로드가 되지 않을 경우 컨테이너 로그에서 에러 메시지를 확인하고, `translated/` 디렉터리 권한을 확인하세요.
- 외부 프록시/리버스 프록시에서 서비스할 경우 `config.js` 내 API 기본 주소를 실제 서비스 도메인에 맞춰 수정하세요.

문의 사항은 저장소 이슈 트래커를 사용하거나 기존 지원 채널로 연락해 주세요.
