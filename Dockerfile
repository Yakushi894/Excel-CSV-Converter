FROM python:3.12-slim
WORKDIR /app
RUN pip install --no-cache-dir openpyxl==3.1.2
COPY app/app.py /app/app.py
ENV PORT=8080 DATA_DIR=/data
EXPOSE 8080
CMD ["python", "/app/app.py"]
