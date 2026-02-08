# choon-stock-analysis-report

AWS Lambda 기반의 **대형주 주식 기술적 분석 리포트 생성기**

SQS 메시지를 트리거로 S3에 저장된 주식 기술적 분석 JSON 데이터를 읽어와, Amazon Bedrock Claude Sonnet 4.5 모델로 분석한 뒤 DOCX/PDF 형식의 투자 리포트를 생성하여 S3에 저장한다.

## 아키텍처

```
SQS → Lambda → S3 (JSON 읽기) → Bedrock Claude Sonnet 4.5 → DOCX 생성 → PDF 변환 → S3 (DOCX/PDF 저장)
```

## 기술 스택

| 구분 | 내용 |
|---|---|
| 런타임 | Python 3.14 (AWS Lambda, Docker 컨테이너) |
| 베이스 이미지 | `public.ecr.aws/shelf/lambda-libreoffice-base:25.8-python3.14-x86_64` |
| AI 모델 | Amazon Bedrock - `us.anthropic.claude-sonnet-4-5-20250929-v1:0` (Cross-region inference) |
| 리전 | ap-northeast-2 (Lambda), us-east-1 (Bedrock) |
| PDF 변환 | LibreOffice 25.8 (headless) |

## 파일 구조

```
choon-stock-analysis-report/
├── lambda_function.py   # Lambda 핸들러 및 전체 로직
├── Dockerfile           # Lambda 컨테이너 이미지 빌드
├── CLAUDE.md            # AI 어시스턴트용 프로젝트 컨텍스트
├── .gitignore
└── .dockerignore
```

## 분석 대상

시가총액 $1,000억 이상 대형주를 대상으로 다음 기술적 지표를 분석한다:

- **SMA 골든크로스**: 15일선이 50일선 상향 돌파 + 120일선 상회
- **SMA 데드크로스**: 50일선이 15일선 상향 돌파
- **MACD 골든크로스**: MACD선이 시그널선 상향 돌파
- **MACD 데드크로스**: MACD선이 시그널선 하향 돌파

## 리포트 구성

1. **분석 개요** - 분석일자, 대상 종목 수, 분석 지표
2. **시장 신호 요약** - 골든/데드크로스 카운트, 종합 분석
3. **매수 추천 종목** - 최우선 매수(이중 골든크로스), MACD 모멘텀 상위 10
4. **매도/주의 종목** - SMA 데드크로스, MACD 약세 하위 10
5. **빅테크 종목 동향** - AAPL, MSFT, GOOGL, AMZN, META, NVDA, TSLA
6. **투자 전략 제안** - 단기/스윙 트레이딩, 리스크 관리
7. **면책 조항**

## 입력 데이터

SQS 메시지 body:

```json
{
  "execution_date": "2025-01-01",
  "s3_location": "s3://bucket/path/to/analysis.json",
  "analyzed_tickers": 100,
  "total_tickers": 120,
  "condition_met_count": 5
}
```

S3 JSON 데이터 주요 키:

| 키 | 설명 |
|---|---|
| `condition_met_tickers` | SMA 골든크로스 종목 |
| `dead_cross_tickers` | SMA 데드크로스 종목 |
| `macd_golden_cross_tickers` | MACD 골든크로스 종목 |
| `macd_dead_cross_tickers` | MACD 데드크로스 종목 |
| `all_results` | 전체 종목 상세 데이터 |

## 출력

입력 JSON과 동일한 S3 경로에 확장자만 변경하여 저장:

- `.docx` - Word 문서 리포트
- `.pdf` - PDF 리포트 (LibreOffice 변환, 실패 시 DOCX만 저장)

## 빌드 및 배포

```bash
# Docker 이미지 빌드
docker build -t choon-stock-analysis-report .

# ECR 푸시 (예시)
docker tag choon-stock-analysis-report:latest <account-id>.dkr.ecr.ap-northeast-2.amazonaws.com/choon-stock-analysis-report:latest
docker push <account-id>.dkr.ecr.ap-northeast-2.amazonaws.com/choon-stock-analysis-report:latest
```

## 의존성

- `boto3` - AWS SDK (S3, Bedrock Runtime)
- `python-docx` - DOCX 문서 생성
- `LibreOffice 25.8` - PDF 변환 (베이스 이미지에 포함)
