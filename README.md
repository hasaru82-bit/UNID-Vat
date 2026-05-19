# 비용 분석 대시보드

SAP · 홈택스 · 참고자료 파일을 브라우저에서 업로드하고 부가세 분석 결과를 Excel로 다운로드하는 웹 앱입니다.

## 필수 환경변수

| 변수 | 설명 | 기본값 |
|------|------|--------|
| `PORT` | 서버 포트 | `5000` |
| `BASE_PATH` | URL 접두사 | `/flask-app` |
| `SESSION_SECRET` | Flask 세션 키 | (필수 설정) |

## 로컬 실행

```bash
pip install -r requirements.txt
python app.py
```

## 배포 (Render / Railway / Heroku)

```bash
# Procfile에 의해 자동 실행됨
gunicorn -w 2 -b 0.0.0.0:$PORT app:app
```

### 환경변수 설정 (배포 플랫폼)

- `SESSION_SECRET` → 임의의 긴 문자열
- `BASE_PATH` → `/` (루트 경로로 배포 시)
- `PORT` → 플랫폼 자동 주입

### BASE_PATH 루트 배포 시

GitHub에서 직접 배포 플랫폼(Render 등)에 올릴 경우 경로 접두사가 없으므로:

```
BASE_PATH=/
```

으로 환경변수를 설정하세요.

## 분석 항목

1. 기타비용
2. KCl
3. 운송료
4. LNG
5. 상품
6. 매출

## 파일 구조

```
flask-app/
├── app.py              # Flask 라우트 및 API
├── analyzer.py         # DataAnalyzer 분석 로직
├── templates/
│   └── index.html      # 대시보드 UI
├── requirements.txt
├── Procfile
└── runtime.txt
```
