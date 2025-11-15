# =============================
#  Install Dependencies
# =============================
!pip install transformers requests beautifulsoup4 openpyxl pandas rouge-score bert-score python-docx

# =============================
#  Imports
# =============================
import requests
from bs4 import BeautifulSoup
import pandas as pd
from transformers import pipeline
from rouge_score import rouge_scorer
from bert_score import score
from docx import Document
from PIL import Image
from io import BytesIO
import os
import math
from docx.shared import Inches

# =============================
#  Function to process a single city
# =============================
def generate_city_summary(excel_path, reference_doc_path, city_name):
    print(f"🔹 Processing {city_name}...")
    
    urls_df = pd.read_excel(excel_path)
    urls = urls_df['Link'].dropna().tolist()
    
    summarizer = pipeline("summarization", model="facebook/bart-large-cnn")
    
    # Fetch per-URL summaries
    def fetch_text(url, max_chars=2000):
        try:
            resp = requests.get(url, timeout=10)
            if resp.status_code != 200:
                return ""
            soup = BeautifulSoup(resp.text, "html.parser")
            paragraphs = [p.get_text() for p in soup.find_all("p")]
            text = " ".join(paragraphs)
            return text[:max_chars]
        except:
            return ""
    
    results = []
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
        results.append({"url": url, "summary": summary})
    
    summaries_df = pd.DataFrame(results)
    summaries_df.to_csv(f"/content/{city_name}_summaries.csv", index=False)
    
    # Fetch up to 5 images (most relevant)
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
                        img_file = f"/content/{city_name}images/image{len(saved_images)+1}.jpg"
                        img.save(img_file)
                        saved_images.append(img_file)
                        seen_links.add(link)
                        found = True
                        break
                except:
                    continue
            if found: break
        if len(saved_images) >= 5: break
    
    # Combine summaries into one
    all_summaries = summaries_df["summary"].dropna().tolist()
    combined_text = " ".join(all_summaries)
    
    try:
        overall_summary = summarizer(combined_text[:3000], max_length=450, min_length=300, do_sample=False)[0]['summary_text']
    except:
        overall_summary = "Failed summarization"
    
    # Save Word document with images
    doc = Document()
    doc.add_heading(f"{city_name} Structured Summary", 0)
    doc.add_paragraph(overall_summary)
    
    for img_file in saved_images:
        doc.add_picture(img_file, width=Inches(5))
        doc.add_paragraph()
    
    docx_path = f"/content/{city_name}_structured_summary_with_images.docx"
    doc.save(docx_path)
    print(f"✅ {city_name} summary saved to {docx_path}")
    
    # Evaluation with ROUGE + BERTScore
    system_summary = overall_summary
    doc_ref = Document(reference_doc_path)
    reference_summary = "\n".join([para.text for para in doc_ref.paragraphs if para.text.strip() != ""])
    
    scorer = rouge_scorer.RougeScorer(['rouge1','rouge2','rougeL'], use_stemmer=True)
    scores = scorer.score(reference_summary, system_summary)
    
    print(f"\n🔹 {city_name} ROUGE Scores")
    for metric, result in scores.items():
        print(f"{metric}: Precision={result.precision:.4f}, Recall={result.recall:.4f}, F1={result.fmeasure:.4f}")
    
    P, R, F1 = score([system_summary], [reference_summary], lang="en", verbose=True)
    print(f"\n🔹 {city_name} BERTScore")
    print(f"Precision: {P.mean().item():.4f}")
    print(f"Recall:    {R.mean().item():.4f}")
    print(f"F1:        {F1.mean().item():.4f}")
    

# =============================
#  Step 4: Run for Brighton & Dublin
# =============================
generate_city_summary("/content/Brighton.xlsx", "/content/Brighton_Reference.docx", "Brighton")
generate_city_summary("/content/Dublin.xlsx", "/content/Dublin_Reference.docx", "Dublin")