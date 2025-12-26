import os
import re
import pandas as pd
from docx import Document
from datetime import datetime

# =========================
# CONFIG
# =========================

INPUT_DIR = "input_docs"
OUTPUT_DIR = "output_csv"

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

FILES = {
    "services": os.path.join(OUTPUT_DIR, "services.csv"),
    "sections": os.path.join(OUTPUT_DIR, "service_sections.csv"),
    "items": os.path.join(OUTPUT_DIR, "section_items.csv"),
    "faqs": os.path.join(OUTPUT_DIR, "services_faq.csv"),
}

START_IDS = {
    "page": 26,
    "section": 68,
    "item": 270,
    "faq": 134
}

NOW = datetime.utcnow().isoformat()

# =========================
# CSV SCHEMAS
# =========================

CSV_SCHEMAS = {
    "services": [
        "id", "title", "achievements",
        "cta1_heading", "cta1_button_text", "cta1_button_link", "cta1_note",
        "cta2_heading", "cta2_button_text", "cta2_button_link", "cta2_note",
        "stats", "desktop_banner", "mobile_banner",
        "slug", "description",
        "meta_title", "meta_desc", "meta_keywords",
        "is_city", "status", "service_type", "city_name",
        "created_at", "updated_at"
    ],
    "sections": [
        "id", "service_id", "title",
        "description", "image", "section_type",
        "created_at", "updated_at"
    ],
    "items": [
        "id", "service_section_id", "title",
        "description", "image",
        "created_at", "updated_at"
    ],
    "faqs": [
        "id", "service_id", "question", "answer",
        "created_at", "updated_at"
    ]
}

# =========================
# UTILITIES
# =========================

class IDGenerator:
    def __init__(self, start):
        self.current = start

    def next(self):
        val = self.current
        self.current += 1
        return val


def slugify(text):
    text = text.lower().strip()
    text = re.sub(r"[^\w\s-]", "", text)
    return re.sub(r"\s+", "-", text)


def normalize(text):
    if not text:
        return ""
    return text.replace("\u00a0", " ").strip()


def append_csv(df, path, columns):
    if df.empty:
        return

    for col in columns:
        if col not in df.columns:
            df[col] = None

    df = df[columns]

    if os.path.exists(path):
        df.to_csv(path, mode="a", header=False, index=False)
    else:
        df.to_csv(path, index=False)


def number_to_word(n):
    words = [
        "one", "two", "three", "four", "five",
        "six", "seven", "eight", "nine", "ten",
        "eleven", "twelve", "thirteen", "fourteen", "fifteen"
    ]
    return words[n - 1] if n <= len(words) else str(n)

# =========================
# PARSER
# =========================

def parse_docx(file_path):
    doc = Document(file_path)
    lines = [normalize(p.text) for p in doc.paragraphs if normalize(p.text)]

    page_id_gen = IDGenerator(START_IDS["page"])
    section_id_gen = IDGenerator(START_IDS["section"])
    item_id_gen = IDGenerator(START_IDS["item"])
    faq_id_gen = IDGenerator(START_IDS["faq"])

    services, sections, items, faqs = [], [], [], []

    current_page = None
    current_section = None
    current_item = None
    current_faq = None

    mode = None
    desc_target = None
    desc_buffer = []

    section_counter = 0  # 🔥 per page section counter

    def flush_description():
        nonlocal desc_buffer, desc_target
        if desc_target is not None:
            desc_target["description"] = " ".join(desc_buffer).strip() or None
        desc_buffer = []
        desc_target = None

    for line in lines:

        # ---------- BLOCK TAGS ----------
        if line.startswith("[["):
            flush_description()

            if line == "[[PAGE]]":
                section_counter = 0  # 🔥 reset per page
                current_page = {
                    "id": page_id_gen.next(),
                    "title": None,
                    "slug": None,
                    "achievements": None,
                    "description": None,
                    "cta1_heading": None,
                    "cta1_button_text": None,
                    "cta1_button_link": None,
                    "cta1_note": None,
                    "cta2_heading": None,
                    "cta2_button_text": None,
                    "cta2_button_link": None,
                    "cta2_note": None,
                    "stats": [],
                    "desktop_banner": None,
                    "mobile_banner": None,
                    "meta_title": None,
                    "meta_desc": None,
                    "meta_keywords": None,
                    "is_city": 1,
                    "status": 1,
                    "service_type": "city",
                    "city_name": "delhi",
                    "created_at": NOW,
                    "updated_at": NOW
                }
                services.append(current_page)
                mode = "PAGE"

            elif line == "[[/PAGE]]":
                if current_page and current_page["title"] and not current_page["slug"]:
                    current_page["slug"] = slugify(current_page["title"])
                mode = None

            elif line == "[[SECTION]]":
                section_counter += 1
                current_section = {
                    "id": section_id_gen.next(),
                    "service_id": current_page["id"],
                    "title": None,
                    "description": None,
                    "image": None,
                    "section_type": f"section_{number_to_word(section_counter)}",
                    "created_at": NOW,
                    "updated_at": NOW
                }
                sections.append(current_section)
                mode = "SECTION"

            elif line == "[[ITEM]]":
                current_item = {
                    "id": item_id_gen.next(),
                    "service_section_id": current_section["id"],
                    "title": None,
                    "description": None,
                    "image": None,
                    "created_at": NOW,
                    "updated_at": NOW
                }
                items.append(current_item)
                mode = "ITEM"

            elif line == "[[FAQ]]":
                current_faq = {
                    "id": faq_id_gen.next(),
                    "service_id": current_page["id"],
                    "question": None,
                    "answer": None,
                    "created_at": NOW,
                    "updated_at": NOW
                }
                faqs.append(current_faq)
                mode = "FAQ"

            continue

        # ---------- TITLE ----------
        if re.match(r"^Title\s*:", line, re.IGNORECASE):
            value = line.split(":", 1)[1].strip()
            if mode == "PAGE":
                current_page["title"] = value
                current_page["slug"] = slugify(value)
            elif mode == "SECTION":
                current_section["title"] = value
            elif mode == "ITEM":
                current_item["title"] = value
            continue

        # ---------- ACHIEVEMENTS ----------
        if re.match(r"^Achievement[s]?\s*:", line, re.IGNORECASE):
            value = line.split(":", 1)[1].strip()
            if mode == "PAGE":
                current_page["achievements"] = value
            continue

        # ---------- DESCRIPTION ----------
        if re.match(r"^Description\s*:", line, re.IGNORECASE):
            desc_buffer = []
            if mode == "PAGE":
                desc_target = current_page
            elif mode == "SECTION":
                desc_target = current_section
            elif mode == "ITEM":
                desc_target = current_item
            continue

        if desc_target is not None:
            desc_buffer.append(line)
            continue

        # ---------- FAQ ----------
        if mode == "FAQ":
            if line.startswith("Q:"):
                current_faq["question"] = line.replace("Q:", "").strip()
            elif line.startswith("A:"):
                current_faq["answer"] = line.replace("A:", "").strip()

    flush_description()
    return services, sections, items, faqs

# =========================
# RUNNER
# =========================

def main():
    for file in os.listdir(INPUT_DIR):
        if file.endswith(".docx"):
            path = os.path.join(INPUT_DIR, file)
            services, sections, items, faqs = parse_docx(path)

            append_csv(pd.DataFrame(services), FILES["services"], CSV_SCHEMAS["services"])
            append_csv(pd.DataFrame(sections), FILES["sections"], CSV_SCHEMAS["sections"])
            append_csv(pd.DataFrame(items), FILES["items"], CSV_SCHEMAS["items"])
            append_csv(pd.DataFrame(faqs), FILES["faqs"], CSV_SCHEMAS["faqs"])

    print("✅ Parsing complete. CSVs generated successfully.")


if __name__ == "__main__":
    main()
