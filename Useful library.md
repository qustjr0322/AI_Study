```bash
[환경 및 기본 유틸리티]
pip install python-dotenv              API 키 등 민감한 정보를 `.env` 파일로 안전하게 관리
pip install requests                   웹 페이지나 API 서버에 HTTP 요청을 보내고 데이터 수신
pip install defusedxml                 파이썬의 기본 XML 파서가 가진 보안 취약점(해킹 공격)을 차단하여 안전하게 XML 데이터를 다루기 위함
pip install pydantic                   LLM이 응답한 데이터의 구조를 정의하고 올바른지 검증

[LLM 및 LangChain 프레임워크]
pip install langchain                  대규모 언어 모델(LLM) 기반의 애플리케이션(RAG, 에이전트 등) 개발을 돕는 통합 프레임워크 메인 패키지
pip install langchain-openai           OpenAI(ChatGPT) 모델 연동 및 LLM 호출
pip install langchain-core             랭체인(LangChain)의 핵심 기능 (프롬프트 템플릿 등) 사용
pip install langchain-community        FAISS, BM25 등 다양한 외부 도구 및 벡터 DB를 LangChain 프레임워크와 연동
pip install langchain-chroma           로컬 환경에서 가볍고 빠르게 사용할 수 있는 오픈소스 벡터 데이터베이스(ChromaDB)를 LangChain과 연동
pip install langchain-text-splitters   긴 문서 분할(Text Splitter) 모듈

[데이터 수집 및 크롤링]
pip install beautifulsoup4             뉴스 기사 등 웹 페이지에서 필요한 텍스트(HTML) 추출(크롤링)
pip install feedparser                 뉴스 RSS 피드 데이터를 쉽게 파싱(읽기)
pip install mojito2                    한국투자증권 Open API 연동 (주식 데이터 수집 및 매매 등)
pip install youtube-search             유튜브에서 특정 키워드로 영상을 검색하고 URL, 제목, 조회수 등의 메타데이터를 빠르게 수집
pip install youtube-transcript-api     유튜브 영상에 포함된 자막(수동 업로드 및 자동 생성 자막) 데이터를 텍스트 형태로 빠르게 추출
pip install selenium                   브라우저를 자동화하여 동적 웹 페이지 크롤링 및 테스트 수행

[검색(RAG) 및 형태소 분석]
pip install kiwipiepy                  고성능 한국어 형태소 분석기 (BM25 토큰화 최적화)
pip install rank-bm25                  키워드 및 단어 빈도 기반의 문맥 검색(BM25 알고리즘) 기능 구현 (희소 검색/Sparse Retrieval)
pip install faiss-cpu                  고차원 임베딩 벡터 간 유사도 초고속 검색(밀집 검색 / Dense Retrieval) 구현           

[데이터 가공 및 UI]
pip install pandas                     수집한 뉴스나 주식 데이터를 표(데이터프레임) 형태로 분석 및 가공
pip install streamlit                  파이썬 코드 몇 줄로 데이터 분석 결과나 LLM 대화용 웹 UI(대시보드)를 손쉽게 구축

[이미지 및 문서 처리 (멀티모달 RAG)]
pip install pdf2image                  PDF 페이지를 이미지로 변환
pip install pillow                     파이썬 기본 이미지 처리 및 변환 (PIL)
pip install opencv-python              컴퓨터 비전 라이브러리로, 이미지/영상 처리, 전처리, 자르기, 필터링 등 수행
pip install openpyxl
pip install customtkinter

