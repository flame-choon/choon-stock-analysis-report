FROM --platform=linux/amd64 public.ecr.aws/shelf/lambda-libreoffice-base:25.8-python3.14-x86_64

# python-docx 설치
RUN pip install python-docx

# Lambda 함수 코드 복사
COPY lambda_function.py ${LAMBDA_TASK_ROOT}/

CMD [ "lambda_function.lambda_handler" ]
