import string
import nltk
from nltk.corpus import stopwords
from nltk.tokenize import word_tokenize
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
import PyPDF2
import docx
from docx import Document
from docx.enum.text import WD_COLOR_INDEX

nltk.download('punkt')
nltk.download('stopwords')

# ---------- FILE READING ----------

def read_pdf(file_path):
    text = ""
    with open(file_path, 'rb') as file:
        reader = PyPDF2.PdfReader(file)
        for page in reader.pages:
            text += page.extract_text() + "\n"
    return text

def read_docx(file_path):
    doc = docx.Document(file_path)
    text = ""
    for para in doc.paragraphs:
        text += para.text + "\n"
    return text

def read_file(file_path):
    if file_path.endswith(".pdf"):
        return read_pdf(file_path)
    elif file_path.endswith(".docx"):
        return read_docx(file_path)
    return ""

# ---------- PREPROCESS ----------

def preprocess(text):
    text = text.lower()
    text = text.translate(str.maketrans('', '', string.punctuation))
    tokens = word_tokenize(text)
    stop_words = set(stopwords.words('english'))
    return [w for w in tokens if w not in stop_words]

# ---------- PARAGRAPH SPLIT ----------

def split_paragraphs(text):
    return [p.strip() for p in text.split('\n') if len(p.strip()) > 30]

# ---------- MATCHING ----------

def compare_paragraphs(paras1, paras2):
    results = []
    total_score = 0
    
    vectorizer = TfidfVectorizer()
    
    for i, p1 in enumerate(paras1):
        best_score = 0
        best_j = -1
        
        for j, p2 in enumerate(paras2):
            vectors = vectorizer.fit_transform([p1, p2])
            score = cosine_similarity(vectors[0], vectors[1])[0][0]
            
            if score > best_score:
                best_score = score
                best_j = j
        
        if best_score > 0.3:
            results.append((i, best_j, best_score, p1))
            total_score += best_score
    
    overall_similarity = (total_score / len(paras1)) * 100
    return results, overall_similarity

# ---------- COMMON WORDS ----------

def get_common_words(p1, p2):
    w1 = set(preprocess(p1))
    w2 = set(preprocess(p2))
    return w1.intersection(w2)

# ---------- HIGHLIGHT FUNCTION ----------

def add_highlighted_paragraph(doc, text, common_words):
    para = doc.add_paragraph()
    words = text.split()
    
    for word in words:
        run = para.add_run(word + " ")
        if word.lower().strip(string.punctuation) in common_words:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW

# ---------- REPORT ----------

def generate_report(results, overall_similarity, paras2):
    doc = Document()
    
    doc.add_heading("Plagiarism Report", 0)
    
    # Overall similarity
    doc.add_heading("SIMILARITY INDEX", level=1)
    doc.add_paragraph(f"{overall_similarity:.2f}%")
    
    doc.add_heading("DETAILED ANALYSIS", level=1)
    
    references = {}
    
    for idx, res in enumerate(results):
        i, j, score, p1 = res
        p2 = paras2[j]
        
        source_id = f"Source {idx+1}"
        references[source_id] = f"File2 Paragraph {j+1}"
        
        doc.add_heading(f"Paragraph {i+1}", level=2)
        
        doc.add_paragraph(
            f"Matches with {source_id} | Similarity: {score*100:.2f}%"
        )
        
        common = get_common_words(p1, p2)
        
        doc.add_paragraph("Original (highlighted matches):")
        add_highlighted_paragraph(doc, p1, common)
        
        doc.add_paragraph("Source (highlighted matches):")
        add_highlighted_paragraph(doc, p2, common)
        
        doc.add_paragraph("-" * 50)
    
    # ---------- REFERENCES SECTION ----------
    
    doc.add_heading("REFERENCES", level=1)
    
    for key, value in references.items():
        doc.add_paragraph(f"{key} → {value}")
    
    doc.save("plagiarism_report.docx")

# ---------- MAIN ----------

file1 = "file1.pdf"
file2 = "file2.docx"

text1 = read_file(file1)
text2 = read_file(file2)

paras1 = split_paragraphs(text1)
paras2 = split_paragraphs(text2)

results, overall_similarity = compare_paragraphs(paras1, paras2)

generate_report(results, overall_similarity, paras2)

print("✅ FINAL REPORT GENERATED")