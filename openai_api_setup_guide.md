# 🚀 Python에서 OpenAI (GPT) API 사용하기 위한 필수 설정 가이드

OpenAI API를 파이썬(Python) 환경에서 안전하고 효율적으로 사용하기 위해 필요한 필수 패키지와 기본 사용법을 안내합니다.

## 1. 필수 패키지 설치

터미널(또는 명령 프롬프트)을 열고 아래 명령어를 실행하여 필수 패키지를 설치합니다.

```bash
pip install openai python-dotenv
```

* **`openai`**: OpenAI에서 공식적으로 제공하는 Python SDK입니다. GPT 모델을 비롯한 OpenAI의 다양한 API 호출을 쉽게 만들어줍니다.
* **`python-dotenv`**: API 키가 코드에 직접 노출되는 것을 방지하기 위해, `.env` 파일에서 환경변수를 안전하게 로드해주는 라이브러리입니다. (보안상 강력히 권장되는 필수 패키지)

---

## 2. API 키 설정 (`.env` 파일)

API 키가 GitHub 등 공개 저장소에 유출되지 않도록, 프로젝트 최상위 디렉토리에 `.env` 파일을 생성하고 아래와 같이 발급받은 API 키를 저장합니다.

**`.env`**
```env
OPENAI_API_KEY=sk-your_actual_api_key_here...
```

> **⚠️ 보안 주의사항**
> `.env` 파일은 절대 GitHub에 커밋하면 안 됩니다! 
> 프로젝트 루트의 `.gitignore` 파일에 반드시 `.env`를 추가하여 키 유출을 방지하세요.

---

## 3. Quick Start (빠른 시작 예제)

패키지 설치와 API 키 설정이 끝났다면, 아래 코드를 작성하여 API가 정상적으로 작동하는지 테스트해 볼 수 있습니다.

**`main.py`**
```python
import os
from dotenv import load_dotenv
from openai import OpenAI

# 1. .env 파일에서 환경변수(API KEY) 로드
load_dotenv()

# 2. OpenAI 클라이언트 생성
# api_key 파라미터를 생략해도 자동으로 os.environ.get("OPENAI_API_KEY")를 찾아서 적용합니다.
client = OpenAI(
    api_key=os.environ.get("OPENAI_API_KEY")
)

# 3. GPT API 호출 (Chat Completions)
try:
    response = client.chat.completions.create(
        model="gpt-4o-mini", # 사용할 모델 (gpt-4o, gpt-4o-mini 등)
        messages=[
            {"role": "system", "content": "당신은 친절하고 유능한 파이썬 개발 보조 AI입니다."},
            {"role": "user", "content": "API 연동 테스트 중이야. 짧게 인사해 줘!"}
        ]
    )

    # 4. 결과 출력
    print("🤖 AI의 답변:", response.choices[0].message.content)

except Exception as e:
    print("❌ 에러가 발생했습니다:", e)
```
