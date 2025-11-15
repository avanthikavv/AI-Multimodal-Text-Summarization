# =============================
# Install Dependencies
# =============================
!pip install transformers requests beautifulsoup4 openpyxl pandas python-docx googletrans==4.0.0-rc1 pillow

# =============================
# Imports
# =============================
import requests
from bs4 import BeautifulSoup
import pandas as pd
from transformers import pipeline
from docx import Document
from PIL import Image
from io import BytesIO
import os
import math
from docx.shared import Inches
from googletrans import Translator

# =============================
# Function to process a single city
# =============================
def generate_city_summary(excel_path, city_name):
    print(f"🔹 Processing {city_name}...")

    # Load URLs
    urls_df = pd.read_excel(excel_path)
    if 'URL' not in urls_df.columns:
        raise ValueError("Excel must have a 'URL' column")
    urls = urls_df['URL'].dropna().tolist()

    # CPU-only summarizer
    summarizer = pipeline("summarization", model="facebook/bart-large-cnn", device=-1)
    translator = Translator()

    # Fetch text from URL
    def fetch_text(url, max_chars=2000):
        try:
            resp = requests.get(url, timeout=10)
            if resp.status_code != 200:
                return ""
            soup = BeautifulSoup(resp.text, "html.parser")
            paragraphs = [p.get_text() for p in soup.find_all("p")]
            return " ".join(paragraphs)[:max_chars]
        except:
            return ""

    # Summarize each URL
    summaries = []
    for i, url in enumerate(urls, 1):
        print(f"[{i}/{len(urls)}] Fetching:", url)
        text = fetch_text(url)
        if text.strip():
            try:
                summary = summarizer(text, max_length=130, min_length=30, do_sample=False)[0]['summary_text']
            except:
                summary = "Summarization failed"
        else:
            summary = "No content fetched"
        summaries.append(summary)

    # Save per-URL summaries CSV
    pd.DataFrame({"URL": urls, "summary": summaries}).to_csv(f"/content/{city_name}_summaries.csv", index=False)

    # =============================
    # Fetch up to 5 most relevant images
    # =============================
    os.makedirs(f"/content/{city_name}_images", exist_ok=True)
    saved_images = []
    seen_links = set()

    def fetch_images(url):
        try:
            resp = requests.get(url, timeout=10)
            if resp.status_code != 200:
                return []
            soup = BeautifulSoup(resp.text, "html.parser")
            imgs = []
            for img in soup.find_all("img"):
                src = img.get("src")
                if src and not src.startswith("data:"):
                    if src.startswith("//"): src = "http:" + src
                    elif src.startswith("/"): src = url.rstrip("/") + src
                    imgs.append(src)
            return imgs
        except:
            return []

    num_blocks = min(5, math.ceil(len(urls)/10))
    for block in range(num_blocks):
        block_urls = urls[block*10:(block+1)*10]
        found = False
        for url in block_urls:
            img_links = fetch_images(url)
            for link in img_links:
                if link in seen_links: continue
                try:
                    img_resp = requests.get(link, timeout=10)
                    if img_resp.status_code == 200:
                        img = Image.open(BytesIO(img_resp.content)).convert("RGB")
                        if img.width < 100 or img.height < 100: continue
                        img_file = f"/content/{city_name}_images/image{len(saved_images)+1}.jpg"
                        img.save(img_file)
                        saved_images.append(img_file)
                        seen_links.add(link)
                        found = True
                        break
                except:
                    continue
            if found: break
        if len(saved_images) >= 5: break

    # =============================
    # Combine summaries and translate to English
    # =============================
    combined_text = " ".join(summaries)
    try:
        overall_summary = summarizer(combined_text[:3000], max_length=450, min_length=300, do_sample=False)[0]['summary_text']
    except:
        overall_summary = "Failed summarization"

    try:
        overall_summary_en = translator.translate(overall_summary, dest='en').text
    except:
        overall_summary_en = overall_summary

    # =============================
    # Save Word document with images
    # =============================
    doc = Document()
    doc.add_heading(f"{city_name} Structured Summary", 0)
    doc.add_paragraph(overall_summary_en)

    for img_file in saved_images:
        doc.add_picture(img_file, width=Inches(5))
        doc.add_paragraph()

    docx_path = f"/content/{city_name}_structured_summary_with_images.docx"
    doc.save(docx_path)
    print(f"✅ {city_name} summary saved to {docx_path}")

# =============================
# Run example for one city at a time
# =============================
# generate_city_summary("/content/Barcelona.xlsx", "Barcelona")
# generate_city_summary("/content/Milan.xlsx", "Milan")
# generate_city_summary("/content/London.xlsx", "London")