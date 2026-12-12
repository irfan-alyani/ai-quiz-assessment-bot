"""
=============================================================================
Project Title: AI-Powered Quiz Generator and Assessment Agent Using Telegram Bot
Single-File Implementation (bot.py)

Core Modules:
  1. Multimodal Notes & Quiz Generator (Whiteboard/Handwritten Photo, Voice, PDF, DOCX, Text)
  2. Ready-to-Submit Document Exporter (Formatted PDF, DOCX, PPTX Slides)
  3. Assignment Grader & Rubric Checker (PDF / DOCX / Handwritten Photo -> Marks + Feedback)
  4. Weak-Topic Tracker & Adaptive Remediation (SQLite Persistence + Flashcards + Retest)
=============================================================================
"""

import os
import re
import io
import html
import json
import sqlite3
import asyncio
import logging
from datetime import datetime
from typing import List, Optional

from dotenv import load_dotenv
from pydantic import BaseModel, Field

# Google GenAI SDK (Official)
from google import genai
from google.genai import types

# Telegram Bot API (v20+ Async)
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.constants import ParseMode, ChatAction
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    filters,
)

# Document Generation Libraries
from fpdf import FPDF
from fpdf.enums import XPos, YPos
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
from pptx.util import Inches as PptxInches, Pt as PptxPt
from pptx.dml.color import RGBColor as PptxRGB


# =============================================================================
# 1. CONFIGURATION & LOGGING
# =============================================================================
load_dotenv()

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.8-flash").strip()
DB_PATH = os.getenv("DB_PATH", "assessment_agent.db").strip()

logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("AssessmentAgentBot")


# =============================================================================
# 2. PYDANTIC SCHEMAS FOR STRUCTURED GEMINI OUTPUTS
# =============================================================================
class NoteSection(BaseModel):
    heading: str = Field(description="Clear section heading")
    explanation: str = Field(description="Detailed yet concise academic explanation")
    bullet_points: List[str] = Field(description="3 to 5 key bullet points")


class QuizQuestion(BaseModel):
    question: str = Field(description="Clear multiple-choice question")
    options: List[str] = Field(description="Exactly 4 answer choices without A/B/C/D prefixes")
    correct_index: int = Field(description="0-based index (0, 1, 2, or 3) of the correct option")
    subtopic: str = Field(description="Specific subtopic name (2-5 words) for weak-topic tracking")
    explanation: str = Field(description="Brief explanation of why the correct answer is right")


class NotesAndQuizResponse(BaseModel):
    title: str = Field(description="Document/Lecture title")
    subject: str = Field(description="Academic subject or domain")
    summary: str = Field(description="Executive summary of the lecture/notes (3-4 sentences)")
    sections: List[NoteSection] = Field(description="3 to 6 structured study sections")
    key_formulas_or_terms: List[str] = Field(description="Important definitions, formulas, or laws")
    references: List[str] = Field(description="2 to 4 relevant academic references or textbooks")
    quiz: List[QuizQuestion] = Field(description="5 to 6 diverse MCQs covering different subtopics")


class RubricItem(BaseModel):
    criterion: str = Field(description="Evaluation criterion name")
    marks_awarded: float = Field(description="Marks awarded for this criterion")
    max_marks: float = Field(description="Maximum marks for this criterion")
    feedback: str = Field(description="Specific justification and comment")


class GradingResponse(BaseModel):
    assignment_title: str = Field(description="Detected assignment title or topic")
    estimated_marks: float = Field(description="Total estimated marks awarded")
    total_marks: float = Field(description="Total possible marks")
    percentage: float = Field(description="Percentage score (0-100)")
    grade: str = Field(description="Letter grade (e.g., A, A-, B+, C)")
    overall_summary: str = Field(description="Overall academic assessment summary")
    rubric_breakdown: List[RubricItem] = Field(description="4 to 5 rubric criteria evaluations")
    mistakes_found: List[str] = Field(description="Specific factual, logical, or formatting mistakes")
    missing_points: List[str] = Field(description="Important concepts or steps missing from submission")
    improvement_suggestions: List[str] = Field(description="Actionable steps to achieve full marks")


class Flashcard(BaseModel):
    topic: str = Field(description="Target weak subtopic")
    front_question: str = Field(description="Revision prompt or conceptual question")
    back_answer: str = Field(description="Clear, memorable answer")
    memory_tip: str = Field(description="Short mnemonic, analogy, or exam tip")


class WeakTopicRemediationResponse(BaseModel):
    revision_summary: str = Field(description="Targeted crash-course summary of the weak topics")
    flashcards: List[Flashcard] = Field(description="4 to 6 high-yield flashcards for weak topics")
    adaptive_quiz: List[QuizQuestion] = Field(description="4 to 5 targeted MCQs on the weak topics")


# =============================================================================
# 3. SQLITE PERSISTENCE LAYER (USERS, SESSIONS & WEAK-TOPIC TRACKER)
# =============================================================================
class Database:
    def __init__(self, db_path: str = DB_PATH):
        self.db_path = db_path
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS users (
                    user_id INTEGER PRIMARY KEY,
                    full_name TEXT,
                    mode TEXT DEFAULT 'notes',
                    custom_rubric TEXT DEFAULT '',
                    last_notes_json TEXT,
                    last_grading_json TEXT,
                    updated_at TEXT
                );

                CREATE TABLE IF NOT EXISTS weak_topics (
                    user_id INTEGER,
                    topic TEXT,
                    wrong_count INTEGER DEFAULT 0,
                    correct_count INTEGER DEFAULT 0,
                    last_updated TEXT,
                    PRIMARY KEY (user_id, topic)
                );

                CREATE TABLE IF NOT EXISTS quiz_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    user_id INTEGER,
                    quiz_title TEXT,
                    score INTEGER,
                    total INTEGER,
                    weak_topics_json TEXT,
                    created_at TEXT
                );
                """
            )

    def upsert_user(self, user_id: int, full_name: str) -> None:
        now = datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO users (user_id, full_name, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(user_id) DO UPDATE SET
                    full_name = excluded.full_name,
                    updated_at = excluded.updated_at
                """,
                (user_id, full_name, now),
            )

    def set_mode(self, user_id: int, mode: str, custom_rubric: Optional[str] = None) -> None:
        now = datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            if custom_rubric is not None:
                conn.execute(
                    "UPDATE users SET mode = ?, custom_rubric = ?, updated_at = ? WHERE user_id = ?",
                    (mode, custom_rubric, now, user_id),
                )
            else:
                conn.execute(
                    "UPDATE users SET mode = ?, updated_at = ? WHERE user_id = ?",
                    (mode, now, user_id),
                )

    def get_user(self, user_id: int) -> dict:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE user_id = ?", (user_id,)).fetchone()
            return dict(row) if row else {"user_id": user_id, "mode": "notes", "custom_rubric": ""}

    def save_last_notes(self, user_id: int, notes: NotesAndQuizResponse) -> None:
        now = datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                "UPDATE users SET last_notes_json = ?, updated_at = ? WHERE user_id = ?",
                (notes.model_dump_json(), now, user_id),
            )

    def get_last_notes(self, user_id: int) -> Optional[NotesAndQuizResponse]:
        with self._connect() as conn:
            row = conn.execute("SELECT last_notes_json FROM users WHERE user_id = ?", (user_id,)).fetchone()
            if row and row["last_notes_json"]:
                return NotesAndQuizResponse.model_validate_json(row["last_notes_json"])
            return None

    def save_last_grading(self, user_id: int, report: GradingResponse) -> None:
        now = datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                "UPDATE users SET last_grading_json = ?, updated_at = ? WHERE user_id = ?",
                (report.model_dump_json(), now, user_id),
            )

    def get_last_grading(self, user_id: int) -> Optional[GradingResponse]:
        with self._connect() as conn:
            row = conn.execute("SELECT last_grading_json FROM users WHERE user_id = ?", (user_id,)).fetchone()
            if row and row["last_grading_json"]:
                return GradingResponse.model_validate_json(row["last_grading_json"])
            return None

    def record_topic_attempt(self, user_id: int, topic: str, is_correct: bool) -> None:
        clean_topic = topic.strip()[:80] or "General Concept"
        now = datetime.now().isoformat(timespec="seconds")
        wrong_inc = 0 if is_correct else 1
        correct_inc = 1 if is_correct else 0
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO weak_topics (user_id, topic, wrong_count, correct_count, last_updated)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(user_id, topic) DO UPDATE SET
                    wrong_count = weak_topics.wrong_count + excluded.wrong_count,
                    correct_count = weak_topics.correct_count + excluded.correct_count,
                    last_updated = excluded.last_updated
                """,
                (user_id, clean_topic, wrong_inc, correct_inc, now),
            )

    def save_quiz_result(self, user_id: int, title: str, score: int, total: int, weak_topics: List[str]) -> None:
        now = datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO quiz_history (user_id, quiz_title, score, total, weak_topics_json, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (user_id, title, score, total, json.dumps(weak_topics), now),
            )

    def get_weak_topics(self, user_id: int, limit: int = 8) -> List[dict]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT topic, wrong_count, correct_count, last_updated
                FROM weak_topics
                WHERE user_id = ? AND wrong_count > 0
                ORDER BY (wrong_count - correct_count) DESC, wrong_count DESC
                LIMIT ?
                """,
                (user_id, limit),
            ).fetchall()
            return [dict(r) for r in rows]

    def clear_weak_topics(self, user_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM weak_topics WHERE user_id = ?", (user_id,))


# =============================================================================
# 4. GEMINI MULTIMODAL AI AGENT
# =============================================================================
class AIAssistant:
    def __init__(self, api_key: str, model_name: str):
        self.client = genai.Client(api_key=api_key)
        self.model = model_name

    def _call_structured(self, contents: list, schema_cls, system_instruction: str):
        response = self.client.models.generate_content(
            model=self.model,
            contents=contents,
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                response_mime_type="application/json",
                response_schema=schema_cls,
                temperature=0.3,
            ),
        )
        if not response.text:
            raise ValueError("Empty response received from Gemini.")
        return schema_cls.model_validate_json(response.text)

    async def generate_notes_and_quiz(self, parts: list, extra_hint: str = "") -> NotesAndQuizResponse:
        system_prompt = (
            "You are an expert university professor and AI Study Agent. "
            "Analyze the provided student input (whiteboard image, handwritten notes, lecture audio, "
            "PDF/document, or text). Extract all educational concepts accurately, organize them into "
            "clean, well-structured academic study notes suitable for submission, include relevant references, "
            "and generate 5 to 6 high-quality MCQs. Each MCQ MUST have exactly 4 options (without A/B/C/D prefixes), "
            "a valid correct_index (0-3), a concise specific subtopic tag, and a helpful explanation."
        )
        prompt_parts = list(parts)
        if extra_hint:
            prompt_parts.insert(0, f"Additional context from student: {extra_hint}")
        else:
            prompt_parts.insert(0, "Convert this study material into structured academic notes and an assessment quiz.")

        return await asyncio.to_thread(
            self._call_structured, prompt_parts, NotesAndQuizResponse, system_prompt
        )

    async def grade_assignment(self, parts: list, custom_rubric: str = "") -> GradingResponse:
        system_prompt = (
            "You are a strict yet constructive University Assignment Grader and Rubric Assessment Agent. "
            "Evaluate the submitted assignment (PDF, DOCX text, or handwritten image). "
            "Check factual accuracy, completeness, clarity, structure, and depth. "
            "If the student provided custom rubric instructions or total marks, follow them strictly; "
            "otherwise grade out of 20 marks using standard academic criteria. "
            "List exact mistakes found, important missing points, and actionable improvement suggestions."
        )
        rubric_text = (
            f"Custom Rubric / Instructions: {custom_rubric}"
            if custom_rubric
            else "Use a balanced 20-mark academic rubric (Conceptual Accuracy, Completeness, Technical Depth, Structure & Formatting)."
        )
        prompt_parts = [f"Grade this assignment submission.\n{rubric_text}"] + list(parts)

        return await asyncio.to_thread(
            self._call_structured, prompt_parts, GradingResponse, system_prompt
        )

    async def generate_remediation(self, weak_topics: List[str], context_title: str = "") -> WeakTopicRemediationResponse:
        system_prompt = (
            "You are an Adaptive Personalized Tutor. A student struggled with specific subtopics on a quiz. "
            "Create a concise crash-course revision summary, 4 to 6 memorable flashcards with memory tips, "
            "and 4 to 5 fresh adaptive MCQs focused strictly on reinforcing those weak subtopics."
        )
        topic_list = ", ".join(weak_topics)
        prompt = (
            f"Context/Subject: {context_title or 'General Studies'}\n"
            f"Weak Topics to Remediate: {topic_list}\n"
            "Generate short revision notes, flashcards, and an adaptive practice quiz."
        )
        return await asyncio.to_thread(
            self._call_structured, [prompt], WeakTopicRemediationResponse, system_prompt
        )


# =============================================================================
# 5. UTILITIES & DOCUMENT GENERATORS (PDF / DOCX / PPTX)
# =============================================================================
def esc(text: str) -> str:
    """Escape text safely for Telegram HTML ParseMode."""
    return html.escape(str(text or ""))


def pdf_safe(text: str) -> str:
    """Normalize Unicode punctuation/math symbols so built-in PDF fonts never crash."""
    replacements = {
        "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "--", "\u2022": "*", "\u25cf": "*",
        "\u2192": "->", "\u2190": "<-", "\u21d2": "=>",
        "\u2264": "<=", "\u2265": ">=", "\u2260": "!=", "\u2248": "~=",
        "\u00d7": "x", "\u00f7": "/", "\u00b1": "+/-", "\u221e": "infinity",
        "\u2026": "...", "\u00a0": " ",
    }
    s = str(text or "")
    for k, v in replacements.items():
        s = s.replace(k, v)
    return s.encode("latin-1", errors="replace").decode("latin-1")


class AcademicPDF(FPDF):
    def __init__(self, doc_title: str):
        super().__init__()
        self.doc_title = pdf_safe(doc_title)[:60]
        self.set_auto_page_break(auto=True, margin=18)

    def header(self):
        if self.page_no() == 1:
            return
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(110, 118, 129)
        self.cell(0, 8, self.doc_title, align="L")
        self.cell(0, 8, "AI Study & Assessment Agent", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="R")
        self.set_draw_color(210, 215, 222)
        self.line(10, self.get_y(), 200, self.get_y())
        self.ln(4)

    def footer(self):
        if self.page_no() == 1:
            return
        self.set_y(-15)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(130, 130, 130)
        self.cell(0, 10, f"Page {self.page_no()}", align="C")


def build_notes_pdf(notes: NotesAndQuizResponse, student_name: str) -> io.BytesIO:
    pdf = AcademicPDF(notes.title)

    # --- Title Page ---
    pdf.add_page()
    pdf.set_fill_color(24, 54, 97)
    pdf.rect(0, 0, 210, 48, style="F")

    pdf.set_y(16)
    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(200, 220, 255)
    pdf.cell(0, 8, "STRUCTURED ACADEMIC STUDY NOTES", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")

    pdf.set_y(75)
    pdf.set_font("Helvetica", "B", 22)
    pdf.set_text_color(24, 54, 97)
    pdf.multi_cell(0, 11, pdf_safe(notes.title), align="C")

    pdf.ln(8)
    pdf.set_font("Helvetica", "I", 13)
    pdf.set_text_color(80, 90, 105)
    pdf.cell(0, 8, f"Subject: {pdf_safe(notes.subject)}", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")

    pdf.ln(28)
    pdf.set_draw_color(24, 54, 97)
    pdf.set_fill_color(245, 248, 252)
    box_y = pdf.get_y()
    pdf.rect(35, box_y, 140, 42, style="FD")
    pdf.set_xy(42, box_y + 7)
    pdf.set_font("Helvetica", "", 11)
    pdf.set_text_color(40, 40, 40)
    pdf.cell(0, 8, f"Prepared For: {pdf_safe(student_name)}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_x(42)
    pdf.cell(0, 8, f"Generated On: {datetime.now().strftime('%B %d, %Y')}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_x(42)
    pdf.cell(0, 8, "Agent: AI Quiz Generator & Assessment Bot", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    # --- Content Pages ---
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.set_text_color(24, 54, 97)
    pdf.cell(0, 9, "1. Executive Summary", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("Helvetica", "", 11)
    pdf.set_text_color(33, 37, 41)
    pdf.multi_cell(0, 6.5, pdf_safe(notes.summary))
    pdf.ln(5)

    # Key Formulas / Terms
    if notes.key_formulas_or_terms:
        pdf.set_font("Helvetica", "B", 14)
        pdf.set_text_color(24, 54, 97)
        pdf.cell(0, 9, "2. Key Terms & Formulas", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.set_font("Helvetica", "", 10.5)
        pdf.set_text_color(33, 37, 41)
        for term in notes.key_formulas_or_terms:
            pdf.set_x(14)
            pdf.multi_cell(0, 6, f"* {pdf_safe(term)}")
        pdf.ln(4)

    # Detailed Sections
    sec_start = 3 if notes.key_formulas_or_terms else 2
    for idx, sec in enumerate(notes.sections, start=sec_start):
        pdf.set_font("Helvetica", "B", 13.5)
        pdf.set_text_color(24, 54, 97)
        pdf.multi_cell(0, 8, f"{idx}. {pdf_safe(sec.heading)}")
        pdf.ln(1)

        pdf.set_font("Helvetica", "", 11)
        pdf.set_text_color(33, 37, 41)
        pdf.multi_cell(0, 6.2, pdf_safe(sec.explanation))
        pdf.ln(2)

        for b in sec.bullet_points:
            pdf.set_x(15)
            pdf.multi_cell(0, 5.8, f"- {pdf_safe(b)}")
        pdf.ln(4)

    # Practice Questions (Self-Check Appendix)
    if notes.quiz:
        pdf.add_page()
        pdf.set_font("Helvetica", "B", 14)
        pdf.set_text_color(24, 54, 97)
        pdf.cell(0, 9, "Practice Assessment Questions", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.ln(2)
        labels = ["A", "B", "C", "D"]
        for i, q in enumerate(notes.quiz, start=1):
            pdf.set_font("Helvetica", "B", 10.5)
            pdf.set_text_color(20, 20, 20)
            pdf.multi_cell(0, 6, f"Q{i}. {pdf_safe(q.question)} [{pdf_safe(q.subtopic)}]")
            pdf.set_font("Helvetica", "", 10)
            for opt_i, opt in enumerate(q.options[:4]):
                pdf.set_x(16)
                pdf.multi_cell(0, 5.5, f"{labels[opt_i]}) {pdf_safe(opt)}")
            ans_idx = max(0, min(q.correct_index, len(q.options) - 1))
            pdf.set_font("Helvetica", "I", 9.5)
            pdf.set_text_color(25, 110, 60)
            pdf.set_x(16)
            pdf.multi_cell(0, 5.5, f"Answer: {labels[ans_idx]} - {pdf_safe(q.explanation)}")
            pdf.ln(3)

    # References
    if notes.references:
        pdf.ln(4)
        pdf.set_font("Helvetica", "B", 13)
        pdf.set_text_color(24, 54, 97)
        pdf.cell(0, 8, "References", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.set_font("Helvetica", "", 10)
        pdf.set_text_color(60, 60, 60)
        for i, ref in enumerate(notes.references, start=1):
            pdf.multi_cell(0, 5.8, f"[{i}] {pdf_safe(ref)}")

    buf = io.BytesIO(bytes(pdf.output()))
    buf.seek(0)
    return buf


def build_notes_docx(notes: NotesAndQuizResponse, student_name: str) -> io.BytesIO:
    doc = Document()

    # Cover Page
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_top = p_top.add_run("\n\nACADEMIC STUDY NOTES & ASSESSMENT PACK\n")
    r_top.bold = True
    r_top.font.size = Pt(12)
    r_top.font.color.rgb = RGBColor(24, 54, 97)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_title = p_title.add_run(notes.title)
    r_title.bold = True
    r_title.font.size = Pt(24)
    r_title.font.color.rgb = RGBColor(15, 35, 70)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run(f"Subject: {notes.subject}\n\n")
    r_sub.italic = True
    r_sub.font.size = Pt(13)

    table = doc.add_table(rows=3, cols=2)
    table.style = "Light Grid Accent 1"
    meta = [
        ("Student Name", student_name),
        ("Date Generated", datetime.now().strftime("%B %d, %Y")),
        ("Generated By", "AI Quiz Generator & Assessment Agent"),
    ]
    for i, (k, v) in enumerate(meta):
        table.rows[i].cells[0].text = k
        table.rows[i].cells[1].text = v

    doc.add_page_break()

    # Summary
    doc.add_heading("1. Executive Summary", level=1)
    doc.add_paragraph(notes.summary)

    # Key Terms
    if notes.key_formulas_or_terms:
        doc.add_heading("2. Key Terms & Formulas", level=1)
        for term in notes.key_formulas_or_terms:
            doc.add_paragraph(term, style="List Bullet")

    # Sections
    sec_start = 3 if notes.key_formulas_or_terms else 2
    for idx, sec in enumerate(notes.sections, start=sec_start):
        doc.add_heading(f"{idx}. {sec.heading}", level=1)
        doc.add_paragraph(sec.explanation)
        for b in sec.bullet_points:
            doc.add_paragraph(b, style="List Bullet")

    # References
    if notes.references:
        doc.add_heading("References", level=1)
        for i, ref in enumerate(notes.references, start=1):
            doc.add_paragraph(f"[{i}] {ref}")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def build_notes_pptx(notes: NotesAndQuizResponse, student_name: str) -> io.BytesIO:
    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)

    # Slide 1: Title Slide
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = notes.title
    if len(s1.placeholders) > 1:
        s1.placeholders[1].text = (
            f"Subject: {notes.subject}\n"
            f"Prepared for: {student_name} | {datetime.now().strftime('%B %d, %Y')}\n"
            "Generated by AI Study & Assessment Agent"
        )

    # Slide 2: Executive Summary & Key Terms
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Executive Summary & Key Terms"
    tf2 = s2.placeholders[1].text_frame
    tf2.word_wrap = True
    tf2.text = notes.summary
    for term in notes.key_formulas_or_terms[:4]:
        p = tf2.add_paragraph()
        p.text = f"Key Term: {term}"
        p.level = 1
        p.font.size = PptxPt(16)

    # Content Slides
    for sec in notes.sections:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = sec.heading
        tf = slide.placeholders[1].text_frame
        tf.word_wrap = True
        tf.text = sec.explanation[:350] + ("..." if len(sec.explanation) > 350 else "")
        tf.paragraphs[0].font.size = PptxPt(16)
        tf.paragraphs[0].font.color.rgb = PptxRGB(30, 50, 90)
        for b in sec.bullet_points[:5]:
            p = tf.add_paragraph()
            p.text = b
            p.level = 1
            p.font.size = PptxPt(15)

    # Final Slide: References
    if notes.references:
        s_ref = prs.slides.add_slide(prs.slide_layouts[1])
        s_ref.shapes.title.text = "References"
        tf_ref = s_ref.placeholders[1].text_frame
        tf_ref.word_wrap = True
        for i, ref in enumerate(notes.references):
            p = tf_ref.paragraphs[0] if i == 0 else tf_ref.add_paragraph()
            p.text = f"[{i + 1}] {ref}"
            p.font.size = PptxPt(16)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


def build_grading_pdf(report: GradingResponse, student_name: str) -> io.BytesIO:
    pdf = AcademicPDF(f"Grading Report - {report.assignment_title}")
    pdf.add_page()

    # Header Banner
    pdf.set_fill_color(24, 54, 97)
    pdf.rect(0, 0, 210, 32, style="F")
    pdf.set_y(10)
    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 10, "ASSIGNMENT ASSESSMENT & RUBRIC REPORT", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")

    pdf.set_y(40)
    pdf.set_font("Helvetica", "B", 14)
    pdf.set_text_color(24, 54, 97)
    pdf.multi_cell(0, 8, pdf_safe(report.assignment_title))

    pdf.set_font("Helvetica", "", 11)
    pdf.set_text_color(50, 50, 50)
    pdf.cell(0, 7, f"Student: {pdf_safe(student_name)} | Date: {datetime.now().strftime('%Y-%m-%d')}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    # Score Summary Box
    pdf.ln(3)
    pdf.set_fill_color(238, 245, 255)
    pdf.set_draw_color(24, 54, 97)
    pdf.set_font("Helvetica", "B", 12)
    pdf.set_text_color(24, 54, 97)
    pdf.cell(
        0, 11,
        f"Estimated Score: {report.estimated_marks:g} / {report.total_marks:g}   |   {report.percentage:.1f}%   |   Grade: {pdf_safe(report.grade)}",
        border=1, fill=True, new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C"
    )

    pdf.ln(5)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, "Overall Feedback", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("Helvetica", "", 10.5)
    pdf.set_text_color(33, 37, 41)
    pdf.multi_cell(0, 6, pdf_safe(report.overall_summary))

    # Rubric Breakdown
    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 12)
    pdf.set_text_color(24, 54, 97)
    pdf.cell(0, 8, "Rubric Breakdown", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    for item in report.rubric_breakdown:
        pdf.set_font("Helvetica", "B", 10.5)
        pdf.set_text_color(20, 20, 20)
        pdf.multi_cell(0, 6, f"- {pdf_safe(item.criterion)}: {item.marks_awarded:g} / {item.max_marks:g}")
        pdf.set_font("Helvetica", "", 10)
        pdf.set_text_color(60, 60, 60)
        pdf.set_x(16)
        pdf.multi_cell(0, 5.5, pdf_safe(item.feedback))

    for title, items in [
        ("Mistakes Found", report.mistakes_found),
        ("Missing Points", report.missing_points),
        ("Suggestions for Improvement", report.improvement_suggestions),
    ]:
        if items:
            pdf.ln(3)
            pdf.set_font("Helvetica", "B", 12)
            pdf.set_text_color(24, 54, 97)
            pdf.cell(0, 8, title, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
            pdf.set_font("Helvetica", "", 10.5)
            pdf.set_text_color(33, 37, 41)
            for entry in items:
                pdf.set_x(14)
                pdf.multi_cell(0, 5.8, f"* {pdf_safe(entry)}")

    buf = io.BytesIO(bytes(pdf.output()))
    buf.seek(0)
    return buf


def build_grading_docx(report: GradingResponse, student_name: str) -> io.BytesIO:
    doc = Document()
    doc.add_heading("Assignment Assessment & Rubric Report", level=0)
    doc.add_paragraph(f"Assignment: {report.assignment_title}")
    doc.add_paragraph(f"Student: {student_name} | Date: {datetime.now().strftime('%B %d, %Y')}")

    score_p = doc.add_paragraph()
    r = score_p.add_run(
        f"Estimated Marks: {report.estimated_marks:g} / {report.total_marks:g} ({report.percentage:.1f}%) — Grade: {report.grade}"
    )
    r.bold = True
    r.font.size = Pt(13)

    doc.add_heading("Overall Summary", level=1)
    doc.add_paragraph(report.overall_summary)

    doc.add_heading("Rubric Breakdown", level=1)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    hdr[0].text = "Criterion"
    hdr[1].text = "Score"
    hdr[2].text = "Feedback"
    for item in report.rubric_breakdown:
        row = table.add_row().cells
        row[0].text = item.criterion
        row[1].text = f"{item.marks_awarded:g} / {item.max_marks:g}"
        row[2].text = item.feedback

    for heading, entries in [
        ("Mistakes Found", report.mistakes_found),
        ("Missing Points", report.missing_points),
        ("Improvement Suggestions", report.improvement_suggestions),
    ]:
        if entries:
            doc.add_heading(heading, level=1)
            for e in entries:
                doc.add_paragraph(e, style="List Bullet")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def extract_text_from_docx(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    chunks = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
            if row_text:
                chunks.append(row_text)
    return "\n".join(chunks)


async def send_long_html(message, text: str, reply_markup=None) -> None:
    """Split long Telegram HTML messages safely at line boundaries."""
    max_len = 3900
    if len(text) <= max_len:
        await message.reply_text(text, parse_mode=ParseMode.HTML, reply_markup=reply_markup)
        return

    parts = []
    current = ""
    for line in text.split("\n"):
        if len(current) + len(line) + 1 > max_len:
            parts.append(current)
            current = line
        else:
            current = f"{current}\n{line}" if current else line
    if current:
        parts.append(current)

    for i, part in enumerate(parts):
        markup = reply_markup if i == len(parts) - 1 else None
        await message.reply_text(part, parse_mode=ParseMode.HTML, reply_markup=markup)


# =============================================================================
# 6. TELEGRAM BOT HANDLERS
# =============================================================================
db = Database()
ai: Optional[AIAssistant] = None


def main_menu_keyboard(current_mode: str) -> InlineKeyboardMarkup:
    notes_label = "✅ Notes & Quiz Mode" if current_mode == "notes" else "📸 Notes & Quiz Mode"
    grade_label = "✅ Assignment Grader" if current_mode == "grade" else "📝 Assignment Grader"
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton(notes_label, callback_data="mode:notes"),
            InlineKeyboardButton(grade_label, callback_data="mode:grade"),
        ],
        [
            InlineKeyboardButton("📊 My Weak Topics", callback_data="weak:view"),
            InlineKeyboardButton("❓ Help & Guide", callback_data="help:show"),
        ],
    ])


def notes_action_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("📄 Export PDF", callback_data="exp:pdf"),
            InlineKeyboardButton("📝 Export DOCX", callback_data="exp:docx"),
            InlineKeyboardButton("📊 Export Slides", callback_data="exp:pptx"),
        ],
        [
            InlineKeyboardButton("🎯 Start Interactive Quiz", callback_data="quiz:start"),
        ],
    ])


def grading_action_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("📄 Download Report (PDF)", callback_data="gexp:pdf"),
            InlineKeyboardButton("📝 Download Report (DOCX)", callback_data="gexp:docx"),
        ],
        [
            InlineKeyboardButton("📸 Switch to Notes Mode", callback_data="mode:notes"),
        ],
    ])


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    state = db.get_user(user.id)

    welcome = (
        f"👋 <b>Welcome, {esc(user.first_name)}!</b>\n\n"
        "🎓 <b>AI-Powered Quiz Generator &amp; Assessment Agent</b>\n"
        "Your all-in-one academic assistant:\n\n"
        "1️⃣ <b>Multimodal Notes &amp; Quiz:</b> Send a whiteboard photo, handwritten register pic, "
        "lecture voice note, PDF/DOCX, or topic text.\n"
        "2️⃣ <b>Ready-to-Submit Files:</b> Export structured notes as <b>PDF, Word (.docx), or Slides (.pptx)</b>.\n"
        "3️⃣ <b>Assignment Grader:</b> Upload your assignment PDF/DOCX/Photo for rubric-based grading &amp; feedback.\n"
        "4️⃣ <b>Weak-Topic Tracker:</b> Tracks mistakes during quizzes and sends targeted flashcards &amp; adaptive retests.\n\n"
        f"📌 <b>Current Mode:</b> <code>{'Notes & Quiz' if state['mode'] == 'notes' else 'Assignment Grader'}</code>\n"
        "Choose a mode below or send your study material right away!"
    )
    await update.message.reply_text(
        welcome,
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu_keyboard(state["mode"]),
    )


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    help_text = (
        "📖 <b>Bot Commands &amp; Usage Guide</b>\n\n"
        "• /start — Main menu &amp; current mode\n"
        "• /notes — Switch to <b>Notes &amp; Quiz Mode</b> (default)\n"
        "• /grade [optional rubric] — Switch to <b>Assignment Grader Mode</b>\n"
        "   <i>Example:</i> <code>/grade Operating Systems, 20 marks, check Deadlock</code>\n"
        "• /quiz &lt;topic&gt; — Generate notes + quiz on any topic\n"
        "   <i>Example:</i> <code>/quiz OSI Model 7 Layers</code>\n"
        "• /weaktopics — View your weak topics &amp; generate flashcards\n\n"
        "💡 <b>Pro Tip:</b> In Notes Mode, just send a voice note, whiteboard photo, or PDF directly!"
    )
    await update.message.reply_text(help_text, parse_mode=ParseMode.HTML)


async def cmd_notes_mode(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    db.set_mode(user.id, "notes")
    await update.message.reply_text(
        "📸 <b>Notes &amp; Quiz Mode Activated!</b>\n"
        "Send a whiteboard photo, handwritten notes pic, lecture voice note, PDF/DOCX, or topic text.",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu_keyboard("notes"),
    )


async def cmd_grade_mode(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    custom_rubric = " ".join(context.args).strip()
    db.set_mode(user.id, "grade", custom_rubric=custom_rubric)

    rubric_msg = (
        f"\n📋 <b>Active Rubric:</b> <i>{esc(custom_rubric)}</i>"
        if custom_rubric
        else "\n📋 <b>Rubric:</b> Standard 20-mark academic rubric (or send custom instructions as text first)."
    )
    await update.message.reply_text(
        f"📝 <b>Assignment Grader Mode Activated!</b>{rubric_msg}\n\n"
        "Now upload your assignment <b>PDF, DOCX, or handwritten Photo</b>.",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu_keyboard("grade"),
    )


async def cmd_quiz(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    topic = " ".join(context.args).strip()
    if not topic:
        await update.message.reply_text("Usage: <code>/quiz &lt;topic&gt;</code>\nExample: <code>/quiz Binary Search Trees</code>", parse_mode=ParseMode.HTML)
        return
    await process_notes_and_quiz(update.message, user.id, [f"Generate comprehensive lecture notes and quiz for the topic: {topic}"])


async def cmd_weaktopics(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    await show_weak_topics(update.message, user.id)


async def show_weak_topics(message, user_id: int) -> None:
    weak = db.get_weak_topics(user_id)
    if not weak:
        await message.reply_text(
            "🌟 <b>No weak topics recorded yet!</b>\nTake a quiz first — any topic you miss will automatically be tracked here.",
            parse_mode=ParseMode.HTML,
        )
        return

    lines = ["📊 <b>Your Weak-Topic Tracker</b>\n"]
    for i, item in enumerate(weak, start=1):
        lines.append(
            f"{i}. <b>{esc(item['topic'])}</b> — ❌ {item['wrong_count']} wrong | ✅ {item['correct_count']} right"
        )
    lines.append("\nTap below to generate targeted revision flashcards &amp; an adaptive retest!")

    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("🧠 Generate Flashcards & Adaptive Quiz", callback_data="weak:remediate")],
        [InlineKeyboardButton("🗑 Clear Tracker History", callback_data="weak:clear")],
    ])
    await message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML, reply_markup=kb)


# =============================================================================
# 7. CORE WORKFLOWS (NOTES+QUIZ, GRADER, ADAPTIVE QUIZ LOOP)
# =============================================================================
async def process_notes_and_quiz(message, user_id: int, parts: list, extra_hint: str = "") -> None:
    status = await message.reply_text("🧠 <i>Analyzing material &amp; generating structured notes + quiz...</i>", parse_mode=ParseMode.HTML)
    await message.chat.send_action(ChatAction.TYPING)

    try:
        notes = await ai.generate_notes_and_quiz(parts, extra_hint=extra_hint)
        db.save_last_notes(user_id, notes)

        # Format clean chat preview
        preview_lines = [
            f"📚 <b>{esc(notes.title)}</b>",
            f"🏷 <i>Subject: {esc(notes.subject)}</i>\n",
            f"<b>Executive Summary:</b>\n{esc(notes.summary)}\n",
            "<b>Sections Covered:</b>",
        ]
        for idx, sec in enumerate(notes.sections, start=1):
            preview_lines.append(f"  {idx}. {esc(sec.heading)}")

        if notes.key_formulas_or_terms:
            preview_lines.append("\n<b>Key Terms / Formulas:</b>")
            for term in notes.key_formulas_or_terms[:5]:
                preview_lines.append(f"  • {esc(term)}")

        preview_lines.append(
            f"\n🎯 <b>Ready:</b> {len(notes.quiz)} adaptive MCQs generated! "
            "Export your ready-to-submit document or start the quiz below:"
        )
        await status.delete()
        await send_long_html(message, "\n".join(preview_lines), reply_markup=notes_action_keyboard())

    except Exception as e:
        logger.exception("Error generating notes and quiz")
        await status.edit_text(f"⚠️ Could not process your input: <code>{esc(str(e)[:300])}</code>", parse_mode=ParseMode.HTML)


async def process_assignment_grading(message, user_id: int, parts: list) -> None:
    state = db.get_user(user_id)
    custom_rubric = state.get("custom_rubric", "")

    status = await message.reply_text("📝 <i>Grading assignment against rubric &amp; checking for missing points...</i>", parse_mode=ParseMode.HTML)
    await message.chat.send_action(ChatAction.TYPING)

    try:
        report = await ai.grade_assignment(parts, custom_rubric=custom_rubric)
        db.save_last_grading(user_id, report)

        lines = [
            "📊 <b>Assignment Assessment Report</b>",
            f"📄 <b>Title:</b> {esc(report.assignment_title)}",
            f"🏆 <b>Estimated Marks:</b> <b>{report.estimated_marks:g} / {report.total_marks:g}</b> "
            f"(<b>{report.percentage:.1f}%</b> — Grade <b>{esc(report.grade)}</b>)\n",
            f"<b>Summary:</b>\n{esc(report.overall_summary)}\n",
            "<b>Rubric Breakdown:</b>",
        ]
        for r in report.rubric_breakdown:
            lines.append(f"• <b>{esc(r.criterion)}:</b> {r.marks_awarded:g}/{r.max_marks:g} — <i>{esc(r.feedback)}</i>")

        if report.mistakes_found:
            lines.append("\n❌ <b>Mistakes Found:</b>")
            for m in report.mistakes_found:
                lines.append(f"• {esc(m)}")

        if report.missing_points:
            lines.append("\n⚠️ <b>Missing Points:</b>")
            for mp in report.missing_points:
                lines.append(f"• {esc(mp)}")

        if report.improvement_suggestions:
            lines.append("\n💡 <b>How to Improve:</b>")
            for sug in report.improvement_suggestions:
                lines.append(f"• {esc(sug)}")

        await status.delete()
        await send_long_html(message, "\n".join(lines), reply_markup=grading_action_keyboard())

    except Exception as e:
        logger.exception("Error grading assignment")
        await status.edit_text(f"⚠️ Grading failed: <code>{esc(str(e)[:300])}</code>", parse_mode=ParseMode.HTML)


async def start_quiz_session(message, context: ContextTypes.DEFAULT_TYPE, title: str, questions: List[QuizQuestion]) -> None:
    if not questions:
        await message.reply_text("⚠️ No quiz questions found in this session.")
        return

    context.user_data["quiz"] = {
        "title": title,
        "questions": [q.model_dump() for q in questions],
        "index": 0,
        "score": 0,
        "wrong_topics": [],
        "answered_current": False,
    }
    await send_quiz_question(message, context)


async def send_quiz_question(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    quiz = context.user_data.get("quiz")
    if not quiz:
        return

    idx = quiz["index"]
    questions = quiz["questions"]
    q = questions[idx]
    labels = ["A", "B", "C", "D"]

    text_lines = [
        f"🎯 <b>Question {idx + 1} of {len(questions)}</b>  |  <i>Topic: {esc(q['subtopic'])}</i>\n",
        f"<b>{esc(q['question'])}</b>\n",
    ]
    buttons = []
    for opt_i, opt_text in enumerate(q["options"][:4]):
        text_lines.append(f"<b>{labels[opt_i]}.</b> {esc(opt_text)}")
        buttons.append(InlineKeyboardButton(f"{labels[opt_i]}", callback_data=f"quiz:ans:{opt_i}"))

    keyboard = InlineKeyboardMarkup([buttons])
    await message.reply_text("\n".join(text_lines), parse_mode=ParseMode.HTML, reply_markup=keyboard)


# =============================================================================
# 8. INCOMING MEDIA & TEXT HANDLERS
# =============================================================================
async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    state = db.get_user(user.id)

    photo = update.message.photo[-1]  # Highest resolution
    tg_file = await context.bot.get_file(photo.file_id)
    buf = io.BytesIO()
    await tg_file.download_to_memory(buf)

    img_part = types.Part.from_bytes(data=buf.getvalue(), mime_type="image/jpeg")
    caption = update.message.caption or ""

    if state["mode"] == "grade":
        parts = [f"Caption/Note: {caption}", img_part] if caption else [img_part]
        await process_assignment_grading(update.message, user.id, parts)
    else:
        await process_notes_and_quiz(
            update.message,
            user.id,
            [img_part],
            extra_hint=caption or "Transcribe and structure all content from this whiteboard/handwritten photo.",
        )


async def handle_voice_or_audio(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)

    media = update.message.voice or update.message.audio
    if media.file_size and media.file_size > 19 * 1024 * 1024:
        await update.message.reply_text("⚠️ Audio file is larger than 19 MB. Please send a shorter clip.")
        return

    mime = media.mime_type or ("audio/ogg" if update.message.voice else "audio/mpeg")
    tg_file = await context.bot.get_file(media.file_id)
    buf = io.BytesIO()
    await tg_file.download_to_memory(buf)

    audio_part = types.Part.from_bytes(data=buf.getvalue(), mime_type=mime)
    caption = update.message.caption or ""

    await process_notes_and_quiz(
        update.message,
        user.id,
        [audio_part],
        extra_hint=caption or "Listen to this lecture recording, transcribe key ideas into structured academic notes, and generate a quiz.",
    )


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    state = db.get_user(user.id)

    doc = update.message.document
    if doc.file_size and doc.file_size > 19 * 1024 * 1024:
        await update.message.reply_text("⚠️ File exceeds 19 MB limit. Please upload a smaller file.")
        return

    filename = (doc.file_name or "file").lower()
    mime = doc.mime_type or ""
    caption = update.message.caption or ""

    tg_file = await context.bot.get_file(doc.file_id)
    buf = io.BytesIO()
    await tg_file.download_to_memory(buf)
    raw_bytes = buf.getvalue()

    parts = []
    if filename.endswith(".pdf") or mime == "application/pdf":
        parts.append(types.Part.from_bytes(data=raw_bytes, mime_type="application/pdf"))
    elif filename.endswith(".docx"):
        extracted = extract_text_from_docx(raw_bytes)
        if not extracted.strip():
            await update.message.reply_text("⚠️ Could not extract text from that DOCX file.")
            return
        parts.append(f"Document Content ({doc.file_name}):\n{extracted}")
    elif filename.endswith((".txt", ".md")) or mime.startswith("text/"):
        parts.append(raw_bytes.decode("utf-8", errors="replace"))
    elif mime.startswith("image/"):
        parts.append(types.Part.from_bytes(data=raw_bytes, mime_type=mime))
    else:
        await update.message.reply_text(
            "⚠️ Unsupported file type. Please upload a <b>PDF, DOCX, TXT, or Image</b>.",
            parse_mode=ParseMode.HTML,
        )
        return

    if caption:
        parts.insert(0, f"Student Note: {caption}")

    if state["mode"] == "grade":
        await process_assignment_grading(update.message, user.id, parts)
    else:
        await process_notes_and_quiz(update.message, user.id, parts, extra_hint=caption)


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    db.upsert_user(user.id, user.full_name)
    state = db.get_user(user.id)
    text = update.message.text.strip()

    if state["mode"] == "grade":
        # Short text in Grade Mode updates the rubric; long text is graded directly as an assignment
        if len(text) < 150:
            db.set_mode(user.id, "grade", custom_rubric=text)
            await update.message.reply_text(
                f"📋 <b>Rubric Updated!</b>\n<i>{esc(text)}</i>\n\nNow upload your assignment PDF, DOCX, or Photo.",
                parse_mode=ParseMode.HTML,
            )
        else:
            await process_assignment_grading(update.message, user.id, [text])
    else:
        await process_notes_and_quiz(update.message, user.id, [text])


# =============================================================================
# 9. CALLBACK QUERY HANDLER (EXPORTS, QUIZ ENGINE, ADAPTIVE REMEDIATION)
# =============================================================================
async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    user = query.from_user
    data = query.data or ""
    db.upsert_user(user.id, user.full_name)

    # Mode Switching
    if data.startswith("mode:"):
        new_mode = data.split(":", 1)[1]
        db.set_mode(user.id, new_mode)
        await query.answer(f"Switched to {new_mode} mode")
        msg = (
            "📸 <b>Notes &amp; Quiz Mode Active</b> — Send a photo, voice note, PDF/DOCX, or text."
            if new_mode == "notes"
            else "📝 <b>Assignment Grader Mode Active</b> — Upload your assignment PDF/DOCX/Photo (or send rubric text first)."
        )
        await query.message.reply_text(msg, parse_mode=ParseMode.HTML, reply_markup=main_menu_keyboard(new_mode))
        return

    if data == "help:show":
        await query.answer()
        await cmd_help(update, context)
        return

    # Notes Export (PDF / DOCX / PPTX)
    if data.startswith("exp:"):
        fmt = data.split(":", 1)[1]
        notes = db.get_last_notes(user.id)
        if not notes:
            await query.answer("No recent notes found! Send study material first.", show_alert=True)
            return

        await query.answer(f"Generating {fmt.upper()} file...")
        await query.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)
        safe_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", notes.title)[:32].strip("_") or "Study_Notes"

        if fmt == "pdf":
            buf = await asyncio.to_thread(build_notes_pdf, notes, user.full_name)
            await query.message.reply_document(buf, filename=f"{safe_slug}.pdf", caption="📄 Ready-to-submit PDF Notes")
        elif fmt == "docx":
            buf = await asyncio.to_thread(build_notes_docx, notes, user.full_name)
            await query.message.reply_document(buf, filename=f"{safe_slug}.docx", caption="📝 Ready-to-submit Word (.docx) Notes")
        elif fmt == "pptx":
            buf = await asyncio.to_thread(build_notes_pptx, notes, user.full_name)
            await query.message.reply_document(buf, filename=f"{safe_slug}.pptx", caption="📊 Ready-to-present PowerPoint Slides")
        return

    # Grading Report Export
    if data.startswith("gexp:"):
        fmt = data.split(":", 1)[1]
        report = db.get_last_grading(user.id)
        if not report:
            await query.answer("No recent grading report found.", show_alert=True)
            return

        await query.answer(f"Generating {fmt.upper()} report...")
        await query.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)
        if fmt == "pdf":
            buf = await asyncio.to_thread(build_grading_pdf, report, user.full_name)
            await query.message.reply_document(buf, filename="Assignment_Grading_Report.pdf", caption="📄 Grading Report (PDF)")
        else:
            buf = await asyncio.to_thread(build_grading_docx, report, user.full_name)
            await query.message.reply_document(buf, filename="Assignment_Grading_Report.docx", caption="📝 Grading Report (DOCX)")
        return

    # Start Quiz from Last Notes
    if data == "quiz:start":
        notes = db.get_last_notes(user.id)
        if not notes or not notes.quiz:
            await query.answer("No quiz available. Generate notes first!", show_alert=True)
            return
        await query.answer("Starting quiz!")
        await start_quiz_session(query.message, context, notes.title, notes.quiz)
        return

    # Answer MCQ
    if data.startswith("quiz:ans:"):
        quiz = context.user_data.get("quiz")
        if not quiz:
            await query.answer("This quiz session has expired. Start a new quiz!", show_alert=True)
            return
        if quiz.get("answered_current"):
            await query.answer("Already answered! Tap Next Question.")
            return

        chosen = int(data.split(":")[2])
        q = quiz["questions"][quiz["index"]]
        correct = max(0, min(q["correct_index"], len(q["options"]) - 1))
        labels = ["A", "B", "C", "D"]
        is_correct = (chosen == correct)

        quiz["answered_current"] = True
        db.record_topic_attempt(user.id, q["subtopic"], is_correct)

        if is_correct:
            quiz["score"] += 1
            verdict = f"✅ <b>Correct!</b> ({labels[correct]})"
        else:
            quiz["wrong_topics"].append(q["subtopic"])
            verdict = f"❌ <b>Incorrect!</b> You chose <b>{labels[chosen]}</b>. Correct answer: <b>{labels[correct]}. {esc(q['options'][correct])}</b>"

        await query.answer("Correct!" if is_correct else "Incorrect!")

        feedback_text = (
            f"{query.message.text_html}\n\n"
            f"───────────────\n"
            f"{verdict}\n"
            f"💡 <i>{esc(q['explanation'])}</i>"
        )
        next_label = "Next Question ➡️" if quiz["index"] + 1 < len(quiz["questions"]) else "🏁 Finish & View Analysis"
        await query.message.edit_text(
            feedback_text,
            parse_mode=ParseMode.HTML,
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(next_label, callback_data="quiz:next")]]),
        )
        return

    # Advance Quiz or Finish + Automatic Weak-Topic Remediation
    if data == "quiz:next":
        quiz = context.user_data.get("quiz")
        if not quiz:
            await query.answer("Quiz session expired.", show_alert=True)
            return

        await query.answer()
        # Remove the Next button from the answered message
        try:
            await query.message.edit_reply_markup(reply_markup=None)
        except Exception:
            pass

        quiz["index"] += 1
        quiz["answered_current"] = False

        if quiz["index"] < len(quiz["questions"]):
            await send_quiz_question(query.message, context)
            return

        # Quiz Completed!
        total = len(quiz["questions"])
        score = quiz["score"]
        pct = (score / total * 100) if total else 0
        unique_weak = list(dict.fromkeys(quiz["wrong_topics"]))
        db.save_quiz_result(user.id, quiz["title"], score, total, unique_weak)
        context.user_data.pop("quiz", None)

        summary_msg = (
            f"🏁 <b>Quiz Completed: {esc(quiz['title'])}</b>\n\n"
            f"🏆 <b>Score:</b> {score} / {total} (<b>{pct:.0f}%</b>)\n"
        )
        if not unique_weak:
            summary_msg += "\n🌟 <b>Excellent!</b> You had zero weak topics in this quiz!"
            await query.message.reply_text(summary_msg, parse_mode=ParseMode.HTML)
            return

        summary_msg += "\n⚠️ <b>Detected Weak Topics:</b>\n" + "\n".join(f"• {esc(t)}" for t in unique_weak)
        summary_msg += "\n\n🧠 <i>Automatically generating targeted revision notes &amp; flashcards for your weak topics...</i>"
        await query.message.reply_text(summary_msg, parse_mode=ParseMode.HTML)

        await trigger_remediation(query.message, context, unique_weak, quiz["title"])
        return

    # Weak Topic Tracker Actions
    if data == "weak:view":
        await query.answer()
        await show_weak_topics(query.message, user.id)
        return

    if data == "weak:clear":
        db.clear_weak_topics(user.id)
        await query.answer("Weak-topic history cleared!")
        await query.message.reply_text("🗑 Your weak-topic history has been reset.", parse_mode=ParseMode.HTML)
        return

    if data == "weak:remediate":
        weak = [w["topic"] for w in db.get_weak_topics(user.id, limit=5)]
        if not weak:
            await query.answer("No weak topics to revise!", show_alert=True)
            return
        await query.answer("Generating adaptive flashcards...")
        await trigger_remediation(query.message, context, weak, "Personal Weak-Topic Review")
        return

    if data == "weak:retest":
        adaptive = context.user_data.get("adaptive_quiz")
        if not adaptive:
            await query.answer("Adaptive retest expired. Generate flashcards again.", show_alert=True)
            return
        await query.answer("Starting adaptive retest!")
        questions = [QuizQuestion.model_validate(q) for q in adaptive["questions"]]
        await start_quiz_session(query.message, context, adaptive["title"], questions)
        return


async def trigger_remediation(message, context: ContextTypes.DEFAULT_TYPE, weak_topics: List[str], context_title: str) -> None:
    await message.chat.send_action(ChatAction.TYPING)
    try:
        rem = await ai.generate_remediation(weak_topics, context_title)
        context.user_data["adaptive_quiz"] = {
            "title": f"Adaptive Retest ({', '.join(weak_topics[:2])})",
            "questions": [q.model_dump() for q in rem.adaptive_quiz],
        }

        lines = [
            "📘 <b>Adaptive Weak-Topic Revision Notes</b>\n",
            f"{esc(rem.revision_summary)}\n",
            "🗂 <b>Revision Flashcards:</b>",
        ]
        for i, fc in enumerate(rem.flashcards, start=1):
            lines.append(
                f"\n<b>Card {i} [{esc(fc.topic)}]</b>\n"
                f"❓ <b>Q:</b> {esc(fc.front_question)}\n"
                f"💡 <b>A:</b> {esc(fc.back_answer)}\n"
                f"🧠 <i>Memory Tip: {esc(fc.memory_tip)}</i>"
            )

        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("🔁 Take Adaptive Retest on Weak Topics", callback_data="weak:retest")]
        ])
        await send_long_html(message, "\n".join(lines), reply_markup=kb)

    except Exception as e:
        logger.exception("Remediation generation failed")
        await message.reply_text(f"⚠️ Could not generate flashcards: <code>{esc(str(e)[:250])}</code>", parse_mode=ParseMode.HTML)


# =============================================================================
# 10. APPLICATION ENTRY POINT
# =============================================================================
def main() -> None:
    global ai

    if not TELEGRAM_BOT_TOKEN:
        raise RuntimeError("Missing TELEGRAM_BOT_TOKEN in environment or .env file.")
    if not GEMINI_API_KEY:
        raise RuntimeError("Missing GEMINI_API_KEY in environment or .env file.")

    ai = AIAssistant(api_key=GEMINI_API_KEY, model_name=GEMINI_MODEL)

    app = ApplicationBuilder().token(TELEGRAM_BOT_TOKEN).build()

    # Command Handlers
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("notes", cmd_notes_mode))
    app.add_handler(CommandHandler("grade", cmd_grade_mode))
    app.add_handler(CommandHandler("quiz", cmd_quiz))
    app.add_handler(CommandHandler("weaktopics", cmd_weaktopics))

    # Callback Button Handler
    app.add_handler(CallbackQueryHandler(handle_callback))

    # Multimodal Message Handlers
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.VOICE | filters.AUDIO, handle_voice_or_audio))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    logger.info("AI Quiz Generator & Assessment Agent started (Model: %s)...", GEMINI_MODEL)
    app.run_polling()


if __name__ == "__main__":
    main()