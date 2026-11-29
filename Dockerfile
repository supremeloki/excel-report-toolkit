# Test environment: the same command CI runs, so failures reproduce locally.
FROM python:3.12-slim

WORKDIR /app
COPY . .
RUN python -m pip install --no-cache-dir -e . pytest openpyxl

CMD ["python", "-m", "pytest", "-q"]
