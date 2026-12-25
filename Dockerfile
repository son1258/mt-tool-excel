FROM python:3.13-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY .streamlit/config.toml .streamlit/
COPY app.py auth.py core.py doi_soat.py mau-doi-soat.xlsx ./
RUN useradd -m app
USER app
CMD ["streamlit", "run", "app.py", "--server.port=8502", "--server.address=0.0.0.0", \
     "--server.headless=true", "--client.toolbarMode=minimal", "--browser.gatherUsageStats=false"]
