FROM python:3.11-slim

RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-impress \
    fonts-nanum \
    fonts-noto-cjk \
    fontconfig \
    && rm -rf /var/lib/apt/lists/*

# Windows '맑은 고딕' 폰트를 NanumGothic으로 매핑해 PPTX 미리보기 깨짐 방지
RUN mkdir -p /etc/fonts/conf.d && printf '<?xml version="1.0"?>\n\
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">\n\
<fontconfig>\n\
  <alias>\n\
    <family>맑은 고딕</family>\n\
    <prefer><family>NanumGothic</family></prefer>\n\
  </alias>\n\
  <alias>\n\
    <family>Malgun Gothic</family>\n\
    <prefer><family>NanumGothic</family></prefer>\n\
  </alias>\n\
</fontconfig>\n' > /etc/fonts/conf.d/99-malgun.conf && fc-cache -fv

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8000"]
