FROM python:3.13-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY app ./app
ENV HOST=0.0.0.0 PORT=18765
EXPOSE 18765
CMD ["python", "-X", "utf8", "app/server.py"]
