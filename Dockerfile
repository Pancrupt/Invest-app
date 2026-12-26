FROM python:3.13-slim
RUN apt-get update && apt-get install -y --no-install-recommends tzdata && rm -rf /var/lib/apt/lists/*
ENV TZ=Europe/Warsaw PYTHONUNBUFFERED=1 PYTHONIOENCODING=utf-8
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY basen2_bot.py basen2_grafik.html ./
RUN useradd -m bot && chown -R bot /app
USER bot
CMD ["python", "basen2_bot.py"]
