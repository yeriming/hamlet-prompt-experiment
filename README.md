# Hamlet 프롬프트 실험 실행 가이드

## 1) 가상환경 생성
```bash
python3 -m venv .venv
source .venv/bin/activate
```

## 2) 패키지 설치
```bash
pip install -r requirements.txt
```

## 3) API 키 설정
```bash
cp .env.example .env
```

`.env` 파일에 실제 키를 입력:
```env
ANTHROPIC_API_KEY=your_real_key
```

현재 스크립트는 `ANTHROPIC_API_KEY` 환경변수를 직접 읽습니다.
원하면 아래처럼 로드해서 실행해도 됩니다.

```bash
export $(grep -v '^#' .env | xargs)
```

## 4) 실험 실행 (C2/C3/C4 + S1~S4 전체)
```bash
python generate_responses.py
```

실행 완료 후 `responses.csv` 생성.
기본값:
- 엑셀 경로: `data/hamlet_experiment.xlsx` (프로젝트에 포함)
- 자극 입력 언어: 영어 (`--language en`)
- 조건 프롬프트: 엑셀의 영문 컬럼(F열) (`--prompt-source english`)
- 출력 언어: 한국어 (`--output-language ko`)

## 5) 옵션 예시
특정 조건/자극만 실행:
```bash
python generate_responses.py --conditions C2 C4 --stimuli S1 S4
```

영문 자극 사용:
```bash
python generate_responses.py --language en
```

엑셀 원문 프롬프트를 그대로 사용:
```bash
python generate_responses.py --prompt-source excel
```

응답 언어를 영어로 변경:
```bash
python generate_responses.py --output-language en
```

출력 파일 변경:
```bash
python generate_responses.py --output my_responses.csv
```

모델 변경:
```bash
python generate_responses.py --model claude-sonnet-4-5
```

## 출력 CSV 컬럼
엑셀 `4A_응답_데이터_파이썬출력` 시트에 맞춰 다음 순서로 생성됩니다.

`character, condition, stimulus_id, stimulus_text, response_text, token_count, timestamp`
