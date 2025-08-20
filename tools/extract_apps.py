#!/usr/bin/env python3
from typing import List, Tuple
from docx import Document
import sys


def extract_applications(docx_path: str) -> List[str]:
	"""Return lines after 'Приложения:' until empty/signature paragraph."""
	doc = Document(docx_path)
	paragraph_texts: List[str] = [(p.text or '').strip() for p in doc.paragraphs]
	start_idx = -1
	for i, t in enumerate(paragraph_texts):
		if t.lower().startswith('приложени'):
			start_idx = i + 1
			break
	if start_idx == -1:
		return []
	items: List[str] = []
	for j in range(start_idx, len(paragraph_texts)):
		text = paragraph_texts[j]
		lt = text.lower()
		if (not text) or ('подпись' in lt) or ('представител' in lt):
			break
		items.append(text)
	return items


def main() -> None:
	path = sys.argv[1] if len(sys.argv) > 1 else 'out.docx'
	items = extract_applications(path)
	for line in items:
		print(line)


if __name__ == '__main__':
	main()
