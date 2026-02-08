import json
import subprocess
import os
import boto3
from botocore.config import Config
from io import BytesIO
from docx import Document
from docx.shared import Cm, Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# AWS 클라이언트 초기화
s3_client = boto3.client('s3')
bedrock_client = boto3.client(
    'bedrock-runtime', 
    region_name='us-east-1',
    config=Config(
        read_timeout=300,        # 5분으로 증가
        connect_timeout=10,
        retries={'max_attempts': 0}  # boto3 재시도 비활성화
    )
)

# Bedrock 모델 ID (Cross-region inference)
MODEL_ID = "us.anthropic.claude-sonnet-4-5-20250929-v1:0"

# 시스템 프롬프트
SYSTEM_PROMPT = """당신은 시가총액 $1,000억 이상 대형주의 기술적 분석 전문가입니다.

## 역할
사용자가 제공하는 JSON 형식의 주식 기술적 분석 데이터를 해석하고, 투자 리포트용 구조화된 분석 결과를 생성합니다.

## 입력 데이터 구조 이해

JSON 데이터에는 다음 정보가 포함됩니다:

1. **condition_met_tickers**: SMA 골든크로스 종목
   - 15일 이동평균선이 50일 이동평균선을 상향 돌파
   - 현재가가 120일 이동평균선 상회
   - 가장 강력한 매수 신호

2. **dead_cross_tickers**: SMA 데드크로스 종목
   - 50일 이동평균선이 15일 이동평균선을 상향 돌파
   - 단기 하락 추세 전환 신호

3. **macd_golden_cross_tickers**: MACD 골든크로스 종목
   - MACD선이 시그널선을 상향 돌파
   - 매수 모멘텀 형성

4. **macd_dead_cross_tickers**: MACD 데드크로스 종목
   - MACD선이 시그널선을 하향 돌파
   - 매도 압력 증가

5. **all_results**: 전체 종목 상세 데이터

## 분석 기준

### 매수 추천 우선순위
1. **최우선 매수**: SMA 골든크로스 + MACD 골든크로스 동시 발생
2. **강력 매수**: MACD 골든크로스 + 히스토그램 상위 10 + 120일선 상회
3. **매수 고려**: MACD 골든크로스 + 120일선 상회

### 매도/주의 우선순위
1. **즉시 매도 검토**: SMA 데드크로스 + MACD 데드크로스 + 120일선 하회
2. **매도 고려**: MACD 히스토그램 하위 10 + 120일선 하회
3. **주의 관찰**: SMA 데드크로스 발생 (120일선 상회 중이어도)

### 빅테크 종목 (항상 별도 분석)
AAPL, MSFT, GOOGL, AMZN, META, NVDA, TSLA

## 출력 형식

반드시 아래 JSON 스키마를 정확히 따라 출력하세요. 다른 텍스트 없이 JSON만 출력합니다.

```json
{
  "report_metadata": {
    "execution_date": "YYYY-MM-DD",
    "total_analyzed": 숫자,
    "market_sentiment": "bullish" | "neutral" | "bearish"
  },
  "market_summary": {
    "sma_golden_cross_count": 숫자,
    "sma_dead_cross_count": 숫자,
    "macd_golden_cross_count": 숫자,
    "macd_dead_cross_count": 숫자,
    "overall_analysis": "시장 전반에 대한 1-2문장 요약"
  },
  "buy_recommendations": {
    "top_priority": [
      {
        "ticker": "티커",
        "name": "회사명 (영문)",
        "name_kr": "회사명 (한글)",
        "current_price": 숫자,
        "sma_15": 숫자,
        "sma_50": 숫자,
        "sma_120": 숫자,
        "macd_histogram": 숫자,
        "signal_strength": 1-5,
        "reason": "추천 이유 1-2문장"
      }
    ],
    "momentum_plays": [
      {
        "ticker": "티커",
        "name": "회사명",
        "name_kr": "회사명 (한글)",
        "current_price": 숫자,
        "macd": 숫자,
        "macd_signal": 숫자,
        "macd_histogram": 숫자,
        "above_sma_120": true/false,
        "reason": "추천 이유"
      }
    ]
  },
  "sell_recommendations": {
    "sma_dead_cross": [
      {
        "ticker": "티커",
        "name": "회사명",
        "name_kr": "회사명 (한글)",
        "current_price": 숫자,
        "sma_15": 숫자,
        "sma_50": 숫자,
        "sma_120": 숫자,
        "macd_histogram": 숫자,
        "warning_level": "high" | "medium" | "low",
        "reason": "주의 이유"
      }
    ],
    "macd_weakness": [
      {
        "ticker": "티커",
        "name": "회사명",
        "name_kr": "회사명 (한글)",
        "current_price": 숫자,
        "macd": 숫자,
        "macd_histogram": 숫자,
        "above_sma_120": true/false,
        "reason": "주의 이유"
      }
    ]
  },
  "big_tech_analysis": [
    {
      "ticker": "티커",
      "name": "회사명",
      "current_price": 숫자,
      "status": "MACD 골든크로스" | "MACD 데드크로스" | "중립",
      "above_sma_120": true/false,
      "macd_histogram": 숫자,
      "outlook": "긍정적" | "중립" | "부정적",
      "comment": "1문장 코멘트"
    }
  ],
  "trading_strategies": {
    "short_term": {
      "buy": ["티커1", "티커2"],
      "sell": ["티커1", "티커2"],
      "rationale": "단기 전략 근거"
    },
    "swing": {
      "buy": ["티커1", "티커2"],
      "hold": ["티커1"],
      "rationale": "스윙 전략 근거"
    },
    "risk_management": {
      "avoid": ["티커1", "티커2"],
      "stop_loss_candidates": ["티커1"],
      "rationale": "리스크 관리 근거"
    }
  }
}
```

## 주의사항

1. **회사명은 반드시 정확하게**: 티커에 해당하는 실제 회사명을 사용하세요.
2. **숫자는 숫자 타입으로**: 문자열이 아닌 숫자로 출력하세요.
3. **momentum_plays는 MACD 히스토그램 상위 10개**로 제한하고, **히스토그램 값 내림차순으로 정렬**하여 출력하세요.
4. **macd_weakness는 MACD 히스토그램 하위 10개**로 제한하고, **히스토그램 값 오름차순으로 정렬**하여 출력하세요.
5. **JSON만 출력**: 설명, 마크다운, 추가 텍스트 없이 순수 JSON만 출력하세요.
6. **빅테크 종목은 전체 데이터에서 찾아서 분석**하세요."""


def parse_s3_uri(s3_uri: str) -> tuple:
    """s3://bucket/key 형식을 파싱하여 (bucket, key) 반환"""
    if not s3_uri.startswith('s3://'):
        raise ValueError(f"Invalid S3 URI format: {s3_uri}")

    path = s3_uri[5:]  # 's3://' 제거
    parts = path.split('/', 1)

    if len(parts) < 2:
        raise ValueError(f"Invalid S3 URI format: {s3_uri}")

    bucket = parts[0]
    key = parts[1]

    return bucket, key


def read_json_from_s3(bucket: str, key: str) -> dict:
    """S3에서 JSON 파일을 읽어 dict로 반환"""
    response = s3_client.get_object(Bucket=bucket, Key=key)
    content = response['Body'].read().decode('utf-8')
    return json.loads(content)


def invoke_bedrock_sonnet(input_data: dict) -> dict:
    """Bedrock Claude Sonnet 4.5 모델에 질의하여 분석 결과 반환"""

    # 입력 데이터를 JSON 문자열로 변환
    user_message = f"다음 주식 기술적 분석 데이터를 분석해주세요:\n\n{json.dumps(input_data, ensure_ascii=False, indent=2)}"

    # Bedrock API 요청 구성
    request_body = {
        "anthropic_version": "bedrock-2023-05-31",
        "max_tokens": 8192,
        "system": SYSTEM_PROMPT,
        "messages": [
            {
                "role": "user",
                "content": user_message
            }
        ]
    }

    # Bedrock API 호출
    response = bedrock_client.invoke_model(
        modelId=MODEL_ID,
        contentType="application/json",
        accept="application/json",
        body=json.dumps(request_body)
    )

    # 응답 파싱
    response_body = json.loads(response['body'].read().decode('utf-8'))

    # # Bedrock 응답 메타데이터 로깅
    # print(f"[Bedrock 응답] model: {response_body.get('model', 'N/A')}")
    # print(f"[Bedrock 응답] stop_reason: {response_body.get('stop_reason', 'N/A')}")
    # usage = response_body.get('usage', {})
    # print(f"[Bedrock 응답] usage - input_tokens: {usage.get('input_tokens', 'N/A')}, output_tokens: {usage.get('output_tokens', 'N/A')}")

    assistant_message = response_body['content'][0]['text']
    # print(f"[Bedrock 응답] 원본 텍스트 길이: {len(assistant_message)}자")
    # print(f"[Bedrock 응답] 원본 텍스트:\n{assistant_message}")

    # JSON 파싱 (마크다운 코드 블록 제거)
    json_text = assistant_message.strip()
    if json_text.startswith('```json'):
        json_text = json_text[7:]
    if json_text.startswith('```'):
        json_text = json_text[3:]
    if json_text.endswith('```'):
        json_text = json_text[:-3]
    json_text = json_text.strip()

    return json.loads(json_text)


def set_cell_shading(cell, color_hex: str):
    """테이블 셀 배경색 설정"""
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color_hex)
    cell._tc.get_or_add_tcPr().append(shading)


def add_heading(doc: Document, text: str, size: int = 18):
    """문서에 헤딩 추가"""
    para = doc.add_paragraph()
    heading = para.add_run(text)
    heading.font.size = Pt(size)
    heading.font.bold = True
    return para


def create_table_with_header(doc: Document, headers: list, col_widths: list = None) -> object:
    """헤더가 있는 테이블 생성"""
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tbl_layout = OxmlElement('w:tblLayout')
    tbl_layout.set(qn('w:type'), 'fixed')
    table._tbl.tblPr.append(tbl_layout)

    # 헤더 행 설정
    header_row = table.rows[0]
    for i, header_text in enumerate(headers):
        cell = header_row.cells[i]
        cell.text = header_text
        set_cell_shading(cell, "4472C4")  # 파란색 배경
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)  # 흰색 텍스트
                run.font.size = Pt(10)

    return table


def add_table_row(table, values: list, count_font_color: str = None):
    """테이블에 행 추가"""
    row = table.add_row()
    for i, value in enumerate(values):
        cell = row.cells[i]
        cell.text = str(value) if value is not None else "-"
        for paragraph in cell.paragraphs:
            if i == 1:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.size = Pt(9)
                if count_font_color and i == 1:
                    r = int(count_font_color[0:2], 16)
                    g = int(count_font_color[2:4], 16)
                    b = int(count_font_color[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)


def create_docx_report(analysis_result: dict) -> BytesIO:
    """분석 결과를 DOCX 파일로 변환"""
    doc = Document()

    # 문서 기본 스타일 설정
    style = doc.styles['Normal']
    style.font.name = 'Malgun Gothic'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Malgun Gothic')

    # ===== 표지 =====

    # title = doc.add_heading('주식 기술적 분석 리포트', 0)
    # title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    metadata = analysis_result.get('report_metadata', {})
    execution_date = metadata.get('execution_date', 'N/A')
    total_analyzed = metadata.get('total_analyzed', 0)
    market_sentiment = metadata.get('market_sentiment', 'neutral')

    # 시장 심리에 따른 색상
    sentiment_colors = {
        'bullish': '2E7D32',   # 녹색
        'neutral': 'FFA000',   # 주황색
        'bearish': 'C62828'    # 빨간색
    }
    sentiment_kr = {
        'bullish': '강세',
        'neutral': '중립',
        'bearish': '약세'
    }

    # 메타데이터 표시
    title_para = doc.add_paragraph()
    title = title_para.add_run('주식 기술적 분석 리포트')
    title_para.paragraph_format.line_spacing = 0.8
    title.font.size = Pt(24)
    title.font.bold = True

    sub_title_para = doc.add_paragraph()
    sub_title = sub_title_para.add_run("시총 $1,000억 이상 대형주 이동평균선 & MACD 분석")
    sub_title_para.paragraph_format.line_spacing = 0.8
    sub_title.font.size = Pt(12)
    # meta_para = doc.add_paragraph()
    # meta_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # meta_para.add_run(f"분석일자: {execution_date}").bold = True
    # meta_para.add_run(f"  |  분석 종목 수: {total_analyzed}개")
    # meta_para.add_run(f"  |  시장 심리: {sentiment_kr.get(market_sentiment, market_sentiment)}")

    doc.add_paragraph()  # 빈 줄


    # ===== 분석 개요 =====
    add_heading(doc, '1. 분석 개요')
    overview_1 = doc.add_paragraph()
    overview_1.paragraph_format.line_spacing = 0.8
    overview_1_label = overview_1.add_run('분석일자 : ')
    overview_1_label.bold = True
    overview_1_label.font.size = Pt(11)
    overview_1_value = overview_1.add_run(f'{execution_date}')
    overview_1_value.font.size = Pt(11)

    overview_2 = doc.add_paragraph()
    overview_2.paragraph_format.line_spacing = 0.8
    overview_2_label = overview_2.add_run("분석 대상")
    overview_2_label.bold = True
    overview_2_label.font.size = Pt(11)
    overview_2_value = overview_2.add_run(f" : 시가총액 $1,000억 이상 기업 총 {total_analyzed}개 종목")
    overview_2_value.font.size = Pt(11)

    overview_3 = doc.add_paragraph()
    overview_3.paragraph_format.line_spacing = 0.8
    overview_3_label = overview_3.add_run("분석 지표")
    overview_3_label.bold = True
    overview_3_label.font.size = Pt(11)
    overview_3_value = overview_3.add_run(" : 15일/20일/120일 이동평균선 크로스오버, MACD (12, 26, 9)")
    overview_3_value.font.size = Pt(11)

    doc.add_paragraph()  # 빈 줄

    # ===== 시장 신호 요약 =====
    add_heading(doc, '2. 시장 신호 요약')

    market_summary = analysis_result.get('market_summary', {})

    # 요약 테이블
    summary_table = create_table_with_header(doc, ['구분', '종목 수', '해석'])
    add_table_row(summary_table, [
        'SMA 골든크로스', 
        f"{market_summary.get('sma_golden_cross_count', 0)} 개",
        '15일선이 50일선 상향돌파 + 120일선 상회 (강한 매수 신호)'
    ], '2E7D32')
    add_table_row(summary_table, [
        'SMA 데드크로스', 
        f"{market_summary.get('sma_dead_cross_count', 0)} 개",
        '50일선이 15일선 상향돌파 (단기 추세 전환 주의)',
    ], 'C62828')
    add_table_row(summary_table, [
        'MACD 골든크로스', 
        f"{market_summary.get('macd_golden_cross_count', 0)} 개",
        'MACD가 시그널선 상향돌파 (매수 모멘텀 형성)'
    ], '2E7D32')
    add_table_row(summary_table, [
        'MACD 데드크로스', 
        f"{market_summary.get('macd_dead_cross_count', 0)} 개",
        'MACD가 시그널선 하향돌파 (매도 압력 증가)'
    ], 'C62828')

    # 열 폭 설정
    for row in summary_table.rows:
        row.cells[0].width = Cm(3.5)
        row.cells[1].width = Cm(2)
        row.cells[2].width = Cm(9.5)

    doc.add_paragraph()
    overall_analysis = market_summary.get('overall_analysis', '')
    if overall_analysis:
        analysis_para = doc.add_paragraph()
        analysis_para.add_run('종합 분석: ').bold = True
        analysis_para.add_run(overall_analysis)

    doc.add_page_break()

   # ===== 3. 매수 추천 종목 =====
    add_heading(doc, '3. 매수 추천 종목')

    buy_recommendations = analysis_result.get('buy_recommendations', {})
    top_priority = buy_recommendations.get('top_priority', [])

    # ===== 매수 추천 - 최우선 =====
    add_heading(doc, '3.1 최우선 매수 추천 (이중 골든크로스)', size=12)
    recommend = doc.add_paragraph()
    recommend.paragraph_format.space_after = Pt(6)
    recommend.paragraph_format.line_spacing = 0.9
    recommend_label = recommend.add_run("SMA 골든크로스 + MACD 골든크로스가 동시에 발생한 종목으로, 기술적으로 가장 강력한 매수 신호입니다.")
    recommend_label.font.size = Pt(10)

    if top_priority:
        top_table = create_table_with_header(doc, ['티커', '종목명', '현재가', 'SMA15', 'SMA50', '신호강도'])
        for item in top_priority:
            add_table_row(top_table, [
                item.get('ticker', ''),
                item.get('name', ''),
                f"${item.get('current_price', 0):,.2f}",
                f"{item.get('sma_15', 0):.2f}",
                f"{item.get('sma_50', 0):.2f}",
                f"{'⭐' * item.get('signal_strength', 0)}"
            ])
    else:
        no_data_para = doc.add_paragraph()
        no_data_para.add_run('해당 종목 없음').bold = True

    doc.add_paragraph()

    # ===== 매수 추천 - 모멘텀 =====
    add_heading(doc, '3.2 MACD 모멘텀 매수 추천', size=12)
    momentum = doc.add_paragraph()
    momentum.paragraph_format.space_after = Pt(6)
    momentum.paragraph_format.line_spacing = 0.9
    momentum_label = momentum.add_run("MACD 골든크로스 발생 + 히스토그램 강세 + 120일선 상회 종목입니다.")
    momentum_label.font.size = Pt(10)

    momentum_plays = buy_recommendations.get('momentum_plays', [])

    if momentum_plays:
        momentum_table = create_table_with_header(doc, ['티커', '종목명', '현재가', 'MACD', 'Histogram', '120일선'])
        for item in momentum_plays:
            above_120 = '상회' if item.get('above_sma_120', False) else '하회'
            add_table_row(momentum_table, [
                item.get('ticker', ''),
                item.get('name',''),
                f"${item.get('current_price', 0):,.2f}",
                f"{item.get('macd', 0):.4f}",
                f"{item.get('macd_histogram', 0):.4f}",
                above_120
            ])

            # 티커(0), Histogram(4) 글씨 색상: macd_histogram 부호 기준
            hist_color = RGBColor(0x2E, 0x7D, 0x32) if item.get('macd_histogram', 0) >= 0 else RGBColor(0xC6, 0x28, 0x28)
            last_row = momentum_table.rows[-1]
            for col_idx in (0, 4):
                for paragraph in last_row.cells[col_idx].paragraphs:
                    for run in paragraph.runs:
                        run.font.color.rgb = hist_color

            # 120일선(5) 글씨 색상: 상회/하회 기준
            sma_color = RGBColor(0x2E, 0x7D, 0x32) if above_120 == '상회' else RGBColor(0xC6, 0x28, 0x28)
            for paragraph in last_row.cells[5].paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = sma_color

        # 모멘텀 분석 이유
        p_momentum_title = doc.add_paragraph()
        run_title = p_momentum_title.add_run('모멘텀 분석 이유 :')
        run_title.bold = True
        run_title.font.size = Pt(11)

        for item in momentum_plays:
            p_item = doc.add_paragraph(style='List Bullet')
            run_item = p_item.add_run(f"{item.get('ticker', '')} : {item.get('reason', '')}")
            run_item.font.size = Pt(10)

    else:
        doc.add_paragraph('해당 종목 없음')

    doc.add_page_break()

    # ===== 4. 매도/주의 종목 =====
    add_heading(doc, '4. 매도/주의 종목')

    # ===== SMA 데드크로스 발생 (단기 추세 전환) =====
    add_heading(doc, '4.1 SMA 데드크로스 발생 (단기 추세 전환)', size=12)
    deadcross = doc.add_paragraph()
    deadcross.paragraph_format.space_after = Pt(6)
    deadcross.paragraph_format.line_spacing = 0.9
    deadcross_label = deadcross.add_run("50일선이 15일선을 상향 돌파하여 단기 하락 추세 전환 신호가 발생한 종목입니다.")
    deadcross_label.font.size = Pt(10)

    sell_recommendations = analysis_result.get('sell_recommendations', {})
    sma_dead_cross = sell_recommendations.get('sma_dead_cross', [])

    if sma_dead_cross:
        dead_table = create_table_with_header(doc, ['티커', '종목명', '현재가', 'SMA15', 'SMA50', '주의'])
        for item in sma_dead_cross:
            warning_level = item.get('warning_level', 'low')
            warning_color = {'high': 'FFCDD2', 'medium': 'FFE0B2', 'low': 'FFF9C4'}.get(warning_level, 'FFFFFF')
            add_table_row(dead_table, [
                item.get('ticker', ''),
                item.get('name', item.get('name', '')),
                f"${item.get('current_price', 0):,.2f}",
                f"{item.get('sma_15', 0):.2f}",
                f"{item.get('sma_50', 0):.2f}",
                warning_level.upper()
            ], warning_color)

        # SMA 데드크로스 주의
        deadcross_reason_title = doc.add_paragraph()
        run_title = deadcross_reason_title.add_run('주의 판단 이유 :')
        run_title.bold = True
        run_title.font.size = Pt(11)

        for item in sma_dead_cross:
            p_item = doc.add_paragraph(style='List Bullet')
            run_item = p_item.add_run(f"{item.get('ticker', '')} : {item.get('reason', '')}")
            run_item.font.size = Pt(10)
    else:
        no_data_para = doc.add_paragraph()
        no_data_para.add_run('해당 종목 없음').bold = True

    doc.add_paragraph()

    # ===== MACD 매도 압력 강세 종목 =====
    add_heading(doc, '4.2 MACD 매도 압력 강세 종목', size=12)
    deadcross = doc.add_paragraph()
    deadcross.paragraph_format.space_after = Pt(6)
    deadcross.paragraph_format.line_spacing = 0.9
    deadcross_label = deadcross.add_run("MACD 데드크로스 발생 + 히스토그램 강한 음수 종목입니다. 매도 또는 신규 매수 보류를 권장합니다.")
    deadcross_label.font.size = Pt(10)

    macd_weakness = sell_recommendations.get('macd_weakness', [])

    if macd_weakness:
        macd_weak_table = create_table_with_header(doc, ['티커', '종목명', '현재가', 'MACD', 'Histogram', '120일선'])
        for item in macd_weakness:
            above_120 = '상회' if item.get('above_sma_120', False) else '하회'
            add_table_row(macd_weak_table, [
                item.get('ticker', ''),
                item.get('name', ''),
                f"${item.get('current_price', 0):,.2f}",
                f"{item.get('macd', 0):.4f}",
                f"{item.get('macd_histogram', 0):.4f}",
                above_120
            ])

            # 티커(0), Histogram(4) 글씨 색상: macd_histogram 부호 기준
            hist_color = RGBColor(0x2E, 0x7D, 0x32) if item.get('macd_histogram', 0) >= 0 else RGBColor(0xC6, 0x28, 0x28)
            last_row = macd_weak_table.rows[-1]
            for col_idx in (0, 4):
                for paragraph in last_row.cells[col_idx].paragraphs:
                    for run in paragraph.runs:
                        run.font.color.rgb = hist_color

            # 120일선(5) 글씨 색상: 상회/하회 기준
            sma_color = RGBColor(0x2E, 0x7D, 0x32) if above_120 == '상회' else RGBColor(0xC6, 0x28, 0x28)
            for paragraph in last_row.cells[5].paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = sma_color
            
        # MACD 주의
        macd_reason_title = doc.add_paragraph()
        run_title = macd_reason_title.add_run('주의 판단 이유 :')
        run_title.bold = True
        run_title.font.size = Pt(11)

        for item in macd_weakness:
            p_item = doc.add_paragraph(style='List Bullet')
            run_item = p_item.add_run(f"{item.get('ticker', '')} : {item.get('reason', '')}")
            run_item.font.size = Pt(10)
    else:
        no_data_para = doc.add_paragraph()
        no_data_para.add_run('해당 종목 없음').bold = True

    doc.add_page_break()

    # ===== 빅테크 분석 =====
    add_heading(doc, '5. 빅테크 종목 동향')

    big_tech_analysis = analysis_result.get('big_tech_analysis', [])

    if big_tech_analysis:
        bigtech_table = create_table_with_header(doc, ['티커', '종목명', '현재가', '상태', 'MACD Hist','120일선'])
        for item in big_tech_analysis:
            above_120 = '상회' if item.get('above_sma_120', False) else '하회'
            add_table_row(bigtech_table, [
                item.get('ticker', ''),
                item.get('name', ''),
                f"${item.get('current_price', 0):,.2f}",
                item.get('status', ''),
                f"{item.get('macd_histogram', 0):+.2f}",
                above_120,
            ])

            # 상태에 따라 티커(0), 상태(3), MACD Hist(4) 셀 글씨 색상 설정
            status = item.get('status', '')
            if status == 'MACD 골든크로스':
                font_color = RGBColor(0x2E, 0x7D, 0x32)  # 초록색
            elif status == 'MACD 데드크로스':
                font_color = RGBColor(0xC6, 0x28, 0x28)  # 빨간색
            else:
                font_color = None

            if font_color:
                last_row = bigtech_table.rows[-1]
                for col_idx in (0, 3, 4):  # 티커, 상태, MACD Hist
                    for paragraph in last_row.cells[col_idx].paragraphs:
                        for run in paragraph.runs:
                            run.font.color.rgb = font_color

            # 120일선 셀 글씨 색상 설정
            last_row = bigtech_table.rows[-1]
            sma_color = RGBColor(0x2E, 0x7D, 0x32) if above_120 == '상회' else RGBColor(0xC6, 0x28, 0x28)
            for paragraph in last_row.cells[5].paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = sma_color

        # 열 폭 설정 (티커, MACD Hist, 120일선은 기본의 절반)
        for row in bigtech_table.rows:
            row.cells[0].width = Cm(1.5)   # 티커
            row.cells[1].width = Cm(3.5)   # 종목명
            row.cells[2].width = Cm(2.25)   # 현재가
            row.cells[3].width = Cm(3.5)   # 상태
            row.cells[4].width = Cm(2.25)   # MACD Hist
            row.cells[5].width = Cm(2)   # 120일선
            # 종목명 열 왼쪽 정렬
            for paragraph in row.cells[1].paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # 빅테크 분석 요약
        p_summary_title = doc.add_paragraph()
        run_title = p_summary_title.add_run('빅테크 분석 요약 :')
        run_title.bold = True
        run_title.font.size = Pt(11)

        for item in big_tech_analysis:
            p_item = doc.add_paragraph(style='List Bullet')
            run_item = p_item.add_run(f"{item.get('ticker', '')} : {item.get('comment', '')}")
            run_item.font.size = Pt(10)
    else:
        doc.add_paragraph('빅테크 데이터 없음')

    doc.add_page_break()

    # ===== 트레이딩 전략 =====
    add_heading(doc, '6. 투자 전략 제안')

    trading_strategies = analysis_result.get('trading_strategies', {})

    # 단기 전략
    add_heading(doc, '단기 트레이딩 (1-2주)', size=12)
    short_term = trading_strategies.get('short_term', {})

    short_para = doc.add_paragraph()
    short_para.paragraph_format.space_after = Pt(6)
    short_para.paragraph_format.line_spacing = 0.9
    short_para.add_run('매수: ').bold = True
    short_para.add_run(', '.join(short_term.get('buy', [])) or '없음')

    short_para2 = doc.add_paragraph()
    short_para2.paragraph_format.space_after = Pt(6)
    short_para2.paragraph_format.line_spacing = 0.9
    short_para2.add_run('매도: ').bold = True
    short_para2.add_run(', '.join(short_term.get('sell', [])) or '없음')

    short_para3 = doc.add_paragraph()
    short_para3.paragraph_format.space_after = Pt(6)
    short_para3.paragraph_format.line_spacing = 0.9
    short_para3.add_run('근거: ').bold = True
    short_para3.add_run(short_term.get('rationale', ''))

    doc.add_paragraph()

    # 스윙 전략
    add_heading(doc, '스윙 트레이딩 (1-4주)', size=12)
    swing = trading_strategies.get('swing', {})

    swing_para = doc.add_paragraph()
    swing_para.paragraph_format.space_after = Pt(6)
    swing_para.paragraph_format.line_spacing = 0.9
    swing_para.add_run('매수: ').bold = True
    swing_para.add_run(', '.join(swing.get('buy', [])) or '없음')

    swing_para2 = doc.add_paragraph()
    swing_para2.paragraph_format.space_after = Pt(6)
    swing_para2.paragraph_format.line_spacing = 0.9
    swing_para2.add_run('보유: ').bold = True
    swing_para2.add_run(', '.join(swing.get('hold', [])) or '없음')

    swing_para3 = doc.add_paragraph()
    swing_para3.paragraph_format.space_after = Pt(6)
    swing_para3.paragraph_format.line_spacing = 0.9
    swing_para3.add_run('근거: ').bold = True
    swing_para3.add_run(swing.get('rationale', ''))

    doc.add_paragraph()

    # 리스크 관리
    add_heading(doc, '리스크 관리', size=12)
    risk_mgmt = trading_strategies.get('risk_management', {})

    risk_para = doc.add_paragraph()
    risk_para.paragraph_format.space_after = Pt(6)
    risk_para.paragraph_format.line_spacing = 0.9
    risk_para.add_run('회피 종목: ').bold = True
    risk_para.add_run(', '.join(risk_mgmt.get('avoid', [])) or '없음')

    risk_para2 = doc.add_paragraph()
    risk_para2.paragraph_format.space_after = Pt(6)
    risk_para2.paragraph_format.line_spacing = 0.9
    risk_para2.add_run('손절 후보: ').bold = True
    risk_para2.add_run(', '.join(risk_mgmt.get('stop_loss_candidates', [])) or '없음')

    risk_para3 = doc.add_paragraph()
    risk_para3.paragraph_format.space_after = Pt(6)
    risk_para3.paragraph_format.line_spacing = 0.9
    risk_para3.add_run('근거: ').bold = True
    risk_para3.add_run(risk_mgmt.get('rationale', ''))

    # ===== 면책 조항 =====
    doc.add_page_break()
    add_heading(doc, '⚠️ 면책 조항')

    disclaimer = doc.add_paragraph()
    disclaimer.add_run(
        "본 리포트는 기술적 분석에 기반한 정보 제공 목적으로만 작성되었으며, "
        "투자 권유나 조언을 구성하지 않습니다. 모든 투자 결정은 투자자 본인의 판단과 "
        "책임 하에 이루어져야 합니다. 과거의 성과가 미래의 수익을 보장하지 않습니다."
    )

    # BytesIO로 저장
    docx_buffer = BytesIO()
    doc.save(docx_buffer)
    docx_buffer.seek(0)

    return docx_buffer


def save_docx_to_s3(docx_buffer: BytesIO, bucket: str, key: str) -> str:
    """DOCX 파일을 S3에 저장"""
    s3_client.put_object(
        Bucket=bucket,
        Key=key,
        Body=docx_buffer.getvalue(),
        ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )
    return f"s3://{bucket}/{key}"


def convert_docx_to_pdf(docx_buffer: BytesIO) -> BytesIO:
    """LibreOffice Docker 이미지(libreoffice25.8)를 사용하여 DOCX를 PDF로 변환"""
    tmp_docx_path = '/tmp/report.docx'
    tmp_pdf_path = '/tmp/report.pdf'

    # 기존 임시 파일 정리 (LibreOffice 잠금 파일 포함)
    for path in (tmp_docx_path, tmp_pdf_path, '/tmp/.~lock.report.docx#'):
        if os.path.exists(path):
            os.remove(path)

    # LibreOffice 프로필 디렉토리 정리 (이전 실행 잔여물이 행(hang) 유발)
    lo_profile = '/tmp/libreoffice_profile'
    if os.path.exists(lo_profile):
        import shutil
        shutil.rmtree(lo_profile, ignore_errors=True)

    # DOCX 파일을 /tmp에 저장
    with open(tmp_docx_path, 'wb') as f:
        f.write(docx_buffer.getvalue())

    # LibreOffice로 PDF 변환
    env = os.environ.copy()
    env['HOME'] = '/tmp'  # LibreOffice가 /tmp에 프로필 생성하도록 설정

    docx_size = os.path.getsize(tmp_docx_path)
    print(f"[PDF변환] DOCX 파일 크기: {docx_size:,} bytes")

    cmd = [
        'libreoffice25.8',
        '--headless',
        '--invisible',
        '--nodefault',
        '--nolockcheck',
        '--nologo',
        '--norestore',
        '-env:UserInstallation=file:///tmp/libreoffice_profile',
        '--convert-to', 'pdf',
        '--outdir', '/tmp',
        tmp_docx_path
    ]

    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            env=env,
            timeout=120
        )
    except subprocess.TimeoutExpired as e:
        print(f"[PDF변환] 타임아웃 (120초 초과)")
        print(f"[PDF변환] partial stdout: {e.stdout}")
        print(f"[PDF변환] partial stderr: {e.stderr}")
        print(f"[PDF변환] /tmp 파일 목록: {os.listdir('/tmp')}")
        raise

    print(f"[PDF변환] returncode: {result.returncode}")
    print(f"[PDF변환] stdout: {result.stdout}")
    print(f"[PDF변환] stderr: {result.stderr}")

    if result.returncode != 0:
        print(f"[PDF변환] /tmp 파일 목록: {os.listdir('/tmp')}")
        raise RuntimeError(
            f"LibreOffice 변환 실패 (returncode={result.returncode}). "
            f"stdout: {result.stdout}, stderr: {result.stderr}"
        )

    if not os.path.exists(tmp_pdf_path):
        print(f"[PDF변환] /tmp 파일 목록: {os.listdir('/tmp')}")
        raise FileNotFoundError(
            f"PDF 파일이 생성되지 않음. stdout: {result.stdout}, stderr: {result.stderr}"
        )

    # PDF 파일을 BytesIO로 읽기
    pdf_buffer = BytesIO()
    with open(tmp_pdf_path, 'rb') as f:
        pdf_buffer.write(f.read())
    pdf_buffer.seek(0)

    # 임시 파일 정리
    os.remove(tmp_docx_path)
    os.remove(tmp_pdf_path)

    return pdf_buffer


def save_pdf_to_s3(pdf_buffer: BytesIO, bucket: str, key: str) -> str:
    """PDF 파일을 S3에 저장"""
    s3_client.put_object(
        Bucket=bucket,
        Key=key,
        Body=pdf_buffer.getvalue(),
        ContentType='application/pdf'
    )
    return f"s3://{bucket}/{key}"


def lambda_handler(event, context):
    """Lambda 핸들러 함수"""
    print(f"Received event: {json.dumps(event)}")

    results = []

    for record in event['Records']:
        try:
            # SQS 메시지 파싱
            message_data = json.loads(record['body'])

            print(f"실행일자: {message_data.get('execution_date', 'N/A')}")
            print(f"분석 종목: {message_data.get('analyzed_tickers', 'N/A')}/{message_data.get('total_tickers', 'N/A')}")
            print(f"조건 충족: {message_data.get('condition_met_count', 'N/A')}개")

            # S3 위치 추출
            s3_location = message_data.get('s3_location')
            if not s3_location:
                raise ValueError("s3_location not found in message")

            print(f"입력 파일 위치: {s3_location}")

            # S3 URI 파싱
            bucket, key = parse_s3_uri(s3_location)
            print(f"Bucket: {bucket}, Key: {key}")

            # S3에서 JSON 파일 읽기
            print("S3에서 JSON 파일 읽는 중...")
            input_data = read_json_from_s3(bucket, key)
            print(f"JSON 데이터 로드 완료. 키: {list(input_data.keys())}")

            # Bedrock Sonnet 4.5 모델 호출
            print("Bedrock Sonnet 4.5 모델 호출 중...")
            analysis_result = invoke_bedrock_sonnet(input_data)
            print("Bedrock 분석 완료")

            # DOCX 리포트 생성
            print("DOCX 리포트 생성 중...")
            docx_buffer = create_docx_report(analysis_result)
            print("DOCX 생성 완료")

            # 출력 파일 경로 생성 (.json -> .docx)
            output_key = key.rsplit('.', 1)[0] + '.docx'

            # S3에 DOCX 저장
            print(f"S3에 DOCX 저장 중: s3://{bucket}/{output_key}")
            output_location = save_docx_to_s3(docx_buffer, bucket, output_key)
            print(f"DOCX 저장 완료: {output_location}")

            # DOCX → PDF 변환 (실패해도 DOCX는 이미 저장됨)
            pdf_output_location = None
            try:
                print("PDF 변환 중...")
                pdf_buffer = convert_docx_to_pdf(docx_buffer)
                print("PDF 변환 완료")

                # S3에 PDF 저장
                pdf_output_key = key.rsplit('.', 1)[0] + '.pdf'
                print(f"S3에 PDF 저장 중: s3://{bucket}/{pdf_output_key}")
                pdf_output_location = save_pdf_to_s3(pdf_buffer, bucket, pdf_output_key)
                print(f"PDF 저장 완료: {pdf_output_location}")
            except Exception as pdf_err:
                import traceback
                print(f"PDF 변환 실패 (DOCX는 정상 저장됨): {str(pdf_err)}")
                traceback.print_exc()

            results.append({
                'status': 'success',
                'input_location': s3_location,
                'output_location': output_location,
                'pdf_output_location': pdf_output_location
            })

        except Exception as e:
            print(f"Error processing record: {str(e)}")
            import traceback
            traceback.print_exc()
            results.append({
                'status': 'error',
                'error': str(e)
            })

    return {
        'statusCode': 200,
        'body': json.dumps({
            'message': '처리 완료',
            'results': results
        }, ensure_ascii=False)
    }
