FROM python:3.12-slim
WORKDIR /app
ENV PYTHONUNBUFFERED=1 PYTHONDONTWRITEBYTECODE=1
COPY main.py /app/main.py
COPY solver /app/solver
ENTRYPOINT ["python", "/app/main.py"]
