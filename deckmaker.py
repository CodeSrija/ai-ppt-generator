import argparse
import json
import os
import random
import re
import sys
from dataclasses import dataclass
from typing import List, Dict, Any, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from ddgs import DDGS
from readability import Document
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

# Optional: LLM via LiteLLM (unified interface)
try:
    from litellm import completion  # type: ignore
    LITELLM_AVAILABLE = True
except Exception:
    LITELLM_AVAILABLE = False


# -------------------------- Utilities --------------------------

def clean_text(text: str) -> str:
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def chunk_text(text: str, max_chars: int = 8000) -> List[str]:
    """Chunk text into pieces <= max_chars, trying to split on sentence boundaries."""
    if len(text) <= max_chars:
        return [text]
    sentences = re.split(r'(?<=[.!?])\s+', text)
    chunks, cur = [], ""
    for s in sentences:
        if len(cur) + len(s) + 1 > max_chars:
            if cur:
                chunks.append(cur)
            cur = s
        else:
            cur = f"{cur} {s}".strip()
    if cur:
        chunks.append(cur)
    return chunks


def bulletize(text: str, max_bullets: int = 6) -> List[str]:
    """Turn long text into bullets by splitting on sentences and trimming."""
    sentences = re.split(r'(?<=[.!?])\s+', clean_text(text))
    bullets = []
    for s in sentences:
        s = s.strip(" -•–")
        if not s:
            continue
        # cap bullet length
        if len(s) > 230:
            s = s[:227] + "..."
        bullets.append(s)
        if len(bullets) >= max_bullets:
            break
    return bullets or ["(content unavailable)"]


@dataclass
class WebDoc:
    url: str
    title: str
    text: str


# -------------------------- Web Search & Crawl --------------------------

def web_search(query: str, num_results: int = 6) -> List[Tuple[str, str]]:
    """
    Search the web with DuckDuckGo. Returns list of (title, url).
    No API key required.
    """
    results = []
    with DDGS(timeout=10) as ddgs:
        for r in ddgs.text(query, max_results=num_results, safesearch="Moderate", region="in-en"):
            title = r.get("title") or r.get("source") or "Result"
            href = r.get("href") or r.get("link") or ""
            if href:
                results.append((title, href))
    return results


def fetch_url(url: str, timeout: int = 12) -> Optional[WebDoc]:
    """Download and extract main text content from a URL using readability-lxml."""
    try:
        resp = requests.get(url, timeout=timeout, headers={"User-Agent": "DeckMaker/1.0 (+https://example.com)"})
        if resp.status_code != 200 or not resp.text:
            return None
        doc = Document(resp.text)
        title = clean_text(doc.short_title() or "")
        html = doc.summary()
        soup = BeautifulSoup(html, "html.parser")
        # Remove scripts/styles/nav/aside/figcaptions likely irrelevant
        for tag in soup(["script", "style", "nav", "aside", "footer", "figcaption"]):
            tag.decompose()
        text = clean_text(soup.get_text(separator=" "))
        if not text or len(text) < 300:
            # fallback: take raw page text
            soup_full = BeautifulSoup(resp.text, "html.parser")
            text = clean_text(soup_full.get_text(separator=" "))
        if len(text) > 120_000:
            text = text[:120_000]
        return WebDoc(url=url, title=title or url, text=text)
    except Exception:
        return None


def gather_corpus(topic: str, n_search: int = 6, n_fetch: int = 5) -> List[WebDoc]:
    search_results = web_search(topic, num_results=n_search)
    corpus = []
    for title, url in search_results[:n_fetch]:
        doc = fetch_url(url)
        if doc:
            corpus.append(doc)
    return corpus


# -------------------------- LLM Synthesis --------------------------

SCHEMA_EXAMPLE = {
    "title": "TITLE OF THE DECK",
    "overview": ["one-line overview bullet", "key scope and context"],
    "slides": [
        {
            "heading": "Key Trend 1",
            "bullets": ["bullet a", "bullet b", "bullet c"]
        },
        {
            "heading": "Key Trend 2",
            "bullets": ["bullet a", "bullet b", "bullet c"]
        },
        {
            "heading": "Key Trend 3",
            "bullets": ["bullet a", "bullet b", "bullet c"]
        },
        {
            "heading": "Key Trend 4",
            "bullets": ["bullet a", "bullet b", "bullet c"]
        }
    ],
    "conclusion": ["main takeaway", "implication", "next step"]
}

def synthesize_with_llm(topic: str, corpus: List[WebDoc], model: str, max_tokens: int = 1200, temperature: float = 0.2) -> Dict[str, Any]:
    import json, re, sys
    snippets = []
    for doc in corpus:
        chunks = chunk_text(doc.text, max_chars=1500)
        digest = chunks[0] if chunks else doc.text[:1500]
        snippets.append(f"Source: {doc.title}\nURL: {doc.url}\nExcerpt: {digest}\n")
    sources_text = "\n\n".join(snippets)[:10_000] or "(no sources fetched)"

    if LITELLM_AVAILABLE:
        system = (
            "You are SlideSmith, an expert in turning research into structured presentation decks. "
            "Output STRICT JSON ONLY with keys: title (str), overview (list[str] 2-6), slides (list of 4 objects with heading, bullets[3-6]), conclusion (list[str] 2-6). "
            "No commentary, markdown, or code fences."
        )
        user = f"TOPIC: {topic}\n\nWEB EXCERPTS:\n{sources_text}\n\nReturn JSON only."
        try:
            resp = completion(
                model=model,
                messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
                temperature=temperature,
                max_tokens=max_tokens,
            )
            content = resp.choices[0].message["content"].strip()

            # Dump raw output for debugging
            with open("llm_raw_output.txt", "w", encoding="utf-8") as f:
                f.write(content)

            try:
                return json.loads(content)
            except json.JSONDecodeError:
                # Extract first {...} block if JSON invalid
                match = re.search(r"\{.*\}", content, re.S)
                if match:
                    try:
                        return json.loads(match.group(0))
                    except json.JSONDecodeError as e2:
                        print(f"[ERROR] JSON parse failed after cleanup: {e2}", file=sys.stderr)
                else:
                    print("[ERROR] No JSON object found in LLM output.", file=sys.stderr)
        except Exception as e:
            print(f"[WARN] LLM synthesis failed, falling back. Reason: {e}", file=sys.stderr)

    # ----- Fallback: extractive summarization -----
    title = f"{topic}: Key Insights"
    overview = bulletize(" ".join(d.text[:1200] for d in corpus[:2]), max_bullets=4) if corpus else ["Scope", "Context"]
    slides = []
    for i in range(4):
        src_text = corpus[i % len(corpus)].text if corpus else topic * 50
        slides.append({"heading": f"Theme {i+1}", "bullets": bulletize(src_text, max_bullets=5)})
    conclusion_text = " ".join(d.text[-800:] for d in corpus[:2]) if corpus else ""
    conclusion = bulletize(conclusion_text, max_bullets=4) or ["Summary", "Implications", "Next steps"]

    return {"title": title, "overview": overview, "slides": slides, "conclusion": conclusion}


# def synthesize_with_llm(topic: str, corpus: List[WebDoc], model: str, max_tokens: int = 1200, temperature: float = 0.2) -> Dict[str, Any]:
    """
    Use LiteLLM to call your LLM provider and produce structured JSON for the deck.
    If LLM is unavailable, fall back to simple extractive summarization.
    """
    # Build sources digest
    snippets = []
    for doc in corpus:
        chunks = chunk_text(doc.text, max_chars=1500)
        digest = chunks[0] if chunks else doc.text[:1500]
        snippets.append(f"Source: {doc.title}\nURL: {doc.url}\nExcerpt: {digest}\n")
    sources_text = "\n\n".join(snippets)[:10_000] or "(no sources fetched)"

    if LITELLM_AVAILABLE:
        system = (
            "You are SlideSmith, an expert in turning research into structured presentation decks. "
            "Combine model knowledge with the provided web excerpts. Verify claims across multiple sources "
            "when possible. Be concise, neutral, and specific. Output STRICT JSON ONLY with the schema keys: "
            "title (str), overview (list[str] 2-6 items), slides (list of 4 objects each with heading, bullets[3-6]), "
            "conclusion (list[str] 2-6 items). Keep bullets short (<= 20 words). No commentary outside JSON."
        )
        user = (
            f"TOPIC: {topic}\n\n"
            f"WEB EXCERPTS (may be partial/duplicate/noisy):\n{sources_text}\n\n"
            "Produce the JSON now. IMPORTANT: Return only JSON. Use balanced, source-grounded facts. "
            "If uncertain, phrase cautiously (e.g., 'Many reports indicate...')."
        )
        try:
            resp = completion(
                model=model,
                messages=[
                    {"role": "system", "content": system},
                    {"role": "user", "content": user},
                ],
                temperature=temperature,
                max_tokens=max_tokens,
            )
            # LiteLLM returns an object compatible with OpenAI chat format
            content = resp.choices[0].message["content"]
            try:
                # Try direct JSON first
                data = json.loads(content)
            except json.JSONDecodeError:
                # If it fails, try to extract the first {...} block
                import re
                match = re.search(r"\{.*\}", content, re.S)
                if match:
                    data = json.loads(match.group(0))
                else:
                    raise  # re-raise if no JSON found
            # validate minimal shape
            assert isinstance(data.get("title", ""), str)
            assert isinstance(data.get("overview", []), list)
            assert isinstance(data.get("slides", []), list) and len(data["slides"]) == 4
            assert isinstance(data.get("conclusion", []), list)
            return data
        except Exception as e:
            print(f"[WARN] LLM synthesis failed, falling back. Reason: {e}", file=sys.stderr)

    # ----- Fallback: simple extractive approach -----
    # Use top sources to form bullets
    title = f"{topic}: Key Insights"
    overview = []
    if corpus:
        overview_text = " ".join(d.text[:1200] for d in corpus[:2])
        overview = bulletize(overview_text, max_bullets=4)
    else:
        overview = ["Context and scope", "Drivers and definitions", "Recent developments", "Why it matters"]

    slides = []
    for i in range(4):
        src_text = corpus[i % len(corpus)].text if corpus else topic * 50
        bullets = bulletize(src_text, max_bullets=5)
        slides.append({"heading": f"Theme {i+1}", "bullets": bullets})

    conclusion_text = " ".join(d.text[-800:] for d in corpus[:2]) if corpus else ""
    conclusion = bulletize(conclusion_text, max_bullets=4) or ["Summary of findings", "Implications", "Next steps"]
    return {"title": title, "overview": overview, "slides": slides, "conclusion": conclusion}


# -------------------------- PowerPoint Builder --------------------------

def add_title_slide(prs: Presentation, title: str, subtitle: Optional[str] = None) -> None:
    layout = prs.slide_layouts[0]  # Title Slide
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = title
    if subtitle is not None:
        slide.placeholders[1].text = subtitle


def add_bullet_slide(prs: Presentation, heading: str, bullets: List[str]) -> None:
    layout = prs.slide_layouts[1]  # Title and Content
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = heading
    body = slide.shapes.placeholders[1].text_frame
    body.clear()
    for i, b in enumerate(bullets):
        if i == 0:
            p = body.paragraphs[0]
        else:
            p = body.add_paragraph()
        p.text = b
        p.level = 0


def apply_theme(prs: Presentation) -> None:
    """Light theme tweaks: larger title font, clean look."""
    for slide in prs.slides:
        for shape in slide.shapes:
            if not hasattr(shape, "text_frame"):
                continue
            tf = shape.text_frame
            for para in tf.paragraphs:
                for run in para.runs:
                    run.font.name = "Calibri"
                    run.font.size = Pt(24)
                    run.font.color.rgb = RGBColor(20, 20, 20)
            # Title sizing
            if slide.shapes.title and shape == slide.shapes.title:
                for para in tf.paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(40)


def build_ppt(structured: Dict[str, Any], topic: str, outfile: str) -> str:
    prs = Presentation()

    # Slide 1: Title
    title = structured.get("title") or topic.title()
    add_title_slide(prs, title=title, subtitle=f"Auto-generated deck on {topic}")

    # Slide 2: Overview
    overview = structured.get("overview", [])
    if isinstance(overview, list) and overview:
        add_bullet_slide(prs, "Overview", overview)
    else:
        add_bullet_slide(prs, "Overview", ["Scope", "Context", "Why now"])

    # Slides 3–6: Key Points (4 slides)
    slides = structured.get("slides", [])
    if isinstance(slides, list) and len(slides) == 4:
        for s in slides:
            heading = s.get("heading", "Key Point")
            bullets = s.get("bullets", [])
            add_bullet_slide(prs, heading, bullets if bullets else ["Detail 1", "Detail 2"])
    else:
        # fallback: make 4 generic slides
        for i in range(4):
            add_bullet_slide(prs, f"Key Point {i+1}", ["Detail 1", "Detail 2", "Detail 3"])

    # Slide 7: Conclusion / Takeaways
    concl = structured.get("conclusion", [])
    add_bullet_slide(prs, "Conclusion & Takeaways", concl if concl else ["Summary", "Implications", "Next steps"])

    apply_theme(prs)
    prs.save(outfile)
    return outfile


# -------------------------- CLI --------------------------

def parse_args():
    p = argparse.ArgumentParser(description="Generate a 7-slide deck from LLM + web search.")
    p.add_argument("--topic", type=str, help="Topic of the deck (e.g., 'LLM Evaluation').")
    p.add_argument("--model", type=str, default=os.getenv("LLM_MODEL", "gpt-3.5-turbo"),
                   help="LLM model name for LiteLLM (default: env LLM_MODEL or gpt-3.5-turbo).")
    p.add_argument("--results", type=int, default=6, help="Number of web search results to fetch (default: 6).")
    p.add_argument("--seed", type=int, default=None, help="Random seed for reproducibility.")
    p.add_argument("--outfile", type=str, default=None, help="Output PPTX filename.")
    return p.parse_args()


def main():
    args = parse_args()
    if args.seed is not None:
        random.seed(args.seed)

    topic = args.topic.strip() if args.topic else None
    if not topic:
        try:
            topic = input("Enter a topic for the deck: ").strip()
        except EOFError:
            print("No topic provided. Exiting.", file=sys.stderr)
            sys.exit(1)

    if not topic:
        print("Empty topic. Exiting.", file=sys.stderr)
        sys.exit(1)

    print(f"[INFO] Searching the web for: {topic}")
    corpus = gather_corpus(topic, n_search=max(3, args.results), n_fetch=max(3, min(args.results, 8)))
    print(f"[INFO] Fetched {len(corpus)} sources.")

    model = args.model
    print(f"[INFO] Using model via LiteLLM: {model} (LiteLLM available: {LITELLM_AVAILABLE})")
    structured = synthesize_with_llm(topic, corpus, model=model)

    outfile = args.outfile or f"deck_{re.sub(r'[^a-zA-Z0-9]+', '_', topic.lower()).strip('_')}.pptx"
    path = build_ppt(structured, topic, outfile)
    print(f"[DONE] Wrote: {path}")


if __name__ == "__main__":
    main()
