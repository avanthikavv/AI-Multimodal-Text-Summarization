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

# =============================
#  Step 1: Fetch URLs & Summarize
# =============================
file_path = "/content/Cork.xlsx"   # Upload your Cork.xlsx
urls_df = pd.read_excel(file_path)
urls = urls_df['Link'].dropna().tolist()

summarizer = pipeline("summarization", model="facebook/bart-large-cnn")

def fetch_text_from_url(url, max_chars=2000):
    try:
        response = requests.get(url, timeout=10)
        if response.status_code != 200:
            return ""
        soup = BeautifulSoup(response.text, "html.parser")
        paragraphs = [p.get_text() for p in soup.find_all("p")]
        text = " ".join(paragraphs)
        return text[:max_chars]
    except:
        return ""

results = []
for i, url in enumerate(urls, start=1):
    print(f"[{i}/{len(urls)}] Processing:", url)
    text = fetch_text_from_url(url)
    if text.strip():
        try:
            summary = summarizer(text, max_length=130, min_length=30, do_sample=False)[0]['summary_text']
        except:
            summary = "Summarization failed"
    else:
        summary = "No content fetched"
    results.append({"url": url, "summary": summary})

results_df = pd.DataFrame(results)
results_df.to_csv("/content/summaries.csv", index=False)

print("✅ Summarization complete. Saved to summaries.csv")

# =============================
#  Step 2: Structured Cork Summary
# =============================
summaries_df = pd.read_csv("/content/summaries.csv")
all_summaries = summaries_df["summary"].dropna().tolist()

chunk_size = 5
chunks = [" ".join(all_summaries[i:i+chunk_size]) for i in range(0, len(all_summaries), chunk_size)]
intermediate_summaries = []
for i, chunk in enumerate(chunks, 1):
    try:
        summary = summarizer(chunk[:3000], max_length=180, min_length=80, do_sample=False)[0]['summary_text']
    except:
        summary = "Failed summarization"
    intermediate_summaries.append(summary)
    print(f"✅ Chunk {i} summarized.")

sections = {
    "Food Security & Sustainability": " ".join(intermediate_summaries[:len(intermediate_summaries)//3]),
    "Community & Non-profits": " ".join(intermediate_summaries[len(intermediate_summaries)//3: 2*len(intermediate_summaries)//3]),
    "Creative & Social Projects": " ".join(intermediate_summaries[2*len(intermediate_summaries)//3:])
}

structured_summary = {}
for section, text in sections.items():
    if text.strip():
        structured_summary[section] = summarizer(text[:3000], max_length=200, min_length=80, do_sample=False)[0]['summary_text']
    else:
        structured_summary[section] = "No content available"

final_input = " ".join(intermediate_summaries)
overall_summary = summarizer(final_input[:3000], max_length=220, min_length=100, do_sample=False)[0]['summary_text']

with open("/content/cork_city_structured_summary.txt", "w") as f:
    for section, summary in structured_summary.items():
        f.write(f"### {section}\n{summary}\n\n")
    f.write("### Overall Insights\n" + overall_summary)

print("✅ Structured Cork City Summary saved to cork_city_structured_summary.txt")

# =============================
#  Step 3: Evaluate with ROUGE + BERTScore
# =============================
with open("/content/cork_city_structured_summary.txt", "r") as f:
    system_summary = f.read()

doc = Document("/content/Cork_FSI_Summary_draft.docx")
reference_summary = "\n".join([para.text for para in doc.paragraphs if para.text.strip() != ""])

print("✅ Loaded summaries")
print("System Summary length:", len(system_summary.split()), "words")
print("Reference Summary length:", len(reference_summary.split()), "words")

scorer = rouge_scorer.RougeScorer(['rouge1','rouge2','rougeL'], use_stemmer=True)
scores = scorer.score(reference_summary, system_summary)

print("\n🔹 ROUGE Scores")
for metric, result in scores.items():
    print(f"{metric}: Precision={result.precision:.4f}, Recall={result.recall:.4f}, F1={result.fmeasure:.4f}")

P, R, F1 = score([system_summary], [reference_summary], lang="en", verbose=True)
print("\n🔹 BERTScore")
print(f"Precision: {P.mean().item():.4f}")
print(f"Recall:    {R.mean().item():.4f}")
print(f"F1:        {F1.mean().item():.4f}")