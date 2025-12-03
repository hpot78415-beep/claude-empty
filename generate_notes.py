#!/usr/bin/env python3
"""
Transcript to Exam Notes Generator
Processes training transcripts into formatted study notes
"""

import re
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH


class TranscriptProcessor:
    """Processes transcript text into structured exam notes"""

    def __init__(self, transcript_path):
        self.transcript_path = transcript_path
        self.content = self._load_transcript()

    def _load_transcript(self):
        """Load transcript from file"""
        try:
            with open(self.transcript_path, 'r', encoding='utf-8') as f:
                return f.read()
        except FileNotFoundError:
            print(f"Error: {self.transcript_path} not found")
            return ""

    def extract_trainer_content(self):
        """Extract trainer-pure content, removing filler talk"""
        # Remove common filler phrases
        filler_patterns = [
            r'\b(um+|uh+|like|you know|sort of|kind of|basically|actually)\b',
            r'\b(okay|alright|so yeah|right)\b(?=\s)',
        ]

        content = self.content
        for pattern in filler_patterns:
            content = re.sub(pattern, '', content, flags=re.IGNORECASE)

        # Clean up extra whitespace
        content = re.sub(r'\s+', ' ', content)
        content = re.sub(r'\n\s*\n+', '\n\n', content)

        return content.strip()

    def parse_into_modules(self, content):
        """Parse content into micro-modules structure"""
        # Split by common topic indicators
        modules = []

        # Look for topic headers (lines that might indicate new topics)
        lines = content.split('\n')
        current_module = {'title': 'Introduction', 'content': []}

        for line in lines:
            line = line.strip()
            if not line:
                continue

            # Detect topic headers (customize based on your transcript format)
            # This is a simple heuristic - adjust based on actual transcript structure
            if self._is_likely_topic_header(line):
                if current_module['content']:
                    modules.append(current_module)
                current_module = {'title': line, 'content': []}
            else:
                current_module['content'].append(line)

        # Add the last module
        if current_module['content']:
            modules.append(current_module)

        return modules if modules else [{'title': 'Study Notes', 'content': lines}]

    def _is_likely_topic_header(self, line):
        """Heuristic to identify topic headers"""
        # Headers are typically:
        # - Short (< 100 chars)
        # - Don't end with periods
        # - May contain keywords like "Module", "Topic", "Section", numbers, etc.
        if len(line) > 100:
            return False

        header_indicators = [
            r'^\d+[\.\):]',  # Starts with number
            r'^(module|topic|section|chapter|part)\s+\d+',  # Module/Topic/etc
            r'^[A-Z][^.!?]*$',  # All caps or title case without ending punctuation
        ]

        for pattern in header_indicators:
            if re.search(pattern, line, re.IGNORECASE):
                return True

        return False

    def compress_to_bullets(self, content_lines):
        """Compress content into exam-ready bullet points"""
        bullets = []

        for line in content_lines:
            # Split long content into sentences
            sentences = re.split(r'[.!?]+', line)

            for sentence in sentences:
                sentence = sentence.strip()
                if len(sentence) < 10:  # Skip very short fragments
                    continue

                # Extract key points (remove redundancy)
                if self._is_meaningful_content(sentence):
                    bullets.append(sentence)

        return bullets

    def _is_meaningful_content(self, text):
        """Filter out non-meaningful content"""
        # Skip if too short or just transitional phrases
        if len(text) < 15:
            return False

        skip_patterns = [
            r'^(so|now|then|next|first|finally|well)\s*$',
            r'^(let\'s|we\'re going to|we will)\s*$',
        ]

        for pattern in skip_patterns:
            if re.match(pattern, text, re.IGNORECASE):
                return False

        return True


class NotesDocumentGenerator:
    """Generates formatted .docx study notes"""

    def __init__(self):
        self.doc = Document()
        self._setup_styles()

    def _setup_styles(self):
        """Configure document styles"""
        # Set default font
        style = self.doc.styles['Normal']
        font = style.font
        font.name = 'Calibri'
        font.size = Pt(14)

    def add_topic(self, title, bullets):
        """Add a topic section with title and bullet points"""
        # Topic title (20-22pt bold)
        heading = self.doc.add_heading(title, level=1)
        heading.runs[0].font.size = Pt(20)
        heading.runs[0].font.bold = True
        heading.runs[0].font.name = 'Calibri'

        # Add bullet points
        for bullet in bullets:
            p = self.doc.add_paragraph(bullet, style='List Bullet')
            p.paragraph_format.space_after = Pt(6)
            for run in p.runs:
                run.font.name = 'Calibri'
                run.font.size = Pt(14)

            # Add screenshot placeholder after practical steps
            if self._is_practical_step(bullet):
                self._add_screenshot_placeholder()

        # Add spacing after topic
        self.doc.add_paragraph()

    def _is_practical_step(self, text):
        """Detect if bullet point describes a practical step"""
        practical_keywords = [
            'click', 'select', 'open', 'navigate', 'enter', 'type',
            'press', 'configure', 'set', 'create', 'add', 'delete',
            'run', 'execute', 'install', 'download'
        ]

        text_lower = text.lower()
        return any(keyword in text_lower for keyword in practical_keywords)

    def _add_screenshot_placeholder(self):
        """Add screenshot placeholder"""
        p = self.doc.add_paragraph()
        p.add_run('[Screenshot Placeholder]').italic = True
        p.paragraph_format.left_indent = Inches(0.5)
        p.paragraph_format.space_after = Pt(12)
        for run in p.runs:
            run.font.color.rgb = None  # Gray color would be RGBColor(128, 128, 128)
            run.font.size = Pt(12)

    def add_subheading(self, text):
        """Add subheading (18pt bold)"""
        heading = self.doc.add_heading(text, level=2)
        heading.runs[0].font.size = Pt(18)
        heading.runs[0].font.bold = True
        heading.runs[0].font.name = 'Calibri'

    def add_page_break(self):
        """Add page break between topics"""
        self.doc.add_page_break()

    def add_resources_section(self):
        """Add Additional Resources section at the end"""
        self.doc.add_page_break()

        heading = self.doc.add_heading('Additional Resources', level=1)
        heading.runs[0].font.size = Pt(20)
        heading.runs[0].font.bold = True
        heading.runs[0].font.name = 'Calibri'

        # Add placeholder bullets for resources
        resources = [
            'Official documentation links',
            'Practice exercises',
            'Video tutorials',
            'Community forums and support'
        ]

        for resource in resources:
            p = self.doc.add_paragraph(resource, style='List Bullet')
            for run in p.runs:
                run.font.name = 'Calibri'
                run.font.size = Pt(14)

    def save(self, output_path):
        """Save document to file"""
        self.doc.save(output_path)
        print(f"Notes saved to {output_path}")


def main():
    """Main execution function"""
    print("Starting transcript processing...")

    # Process transcript
    processor = TranscriptProcessor('transcript.txt')

    if not processor.content:
        print("Warning: transcript.txt is empty or not found")
        print("Creating sample output document...")

    # Extract and process content
    cleaned_content = processor.extract_trainer_content()
    modules = processor.parse_into_modules(cleaned_content)

    # Generate document
    doc_gen = NotesDocumentGenerator()

    for i, module in enumerate(modules):
        bullets = processor.compress_to_bullets(module['content'])

        if bullets:
            doc_gen.add_topic(module['title'], bullets)

            # Add page break between topics (except last one)
            if i < len(modules) - 1:
                doc_gen.add_page_break()

    # Add resources section
    doc_gen.add_resources_section()

    # Save document
    doc_gen.save('notes_output.docx')
    print("Processing complete!")


if __name__ == '__main__':
    main()
