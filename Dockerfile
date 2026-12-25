FROM python:3.12-slim

WORKDIR /app

COPY server.py xlsx_utils.py ./
COPY static/ ./static/
COPY templates/ ./templates/

RUN mkdir -p /app/data

ENV HOST=0.0.0.0
ENV PORT=8080
ENV DB_PATH=/app/data/tracker.db
ENV PYTHONUNBUFFERED=1

EXPOSE 8080

CMD ["python", "server.py"]
