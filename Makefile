MAIN := main

.PHONY: all windows pptx watch clean distclean

all:
	latexmk $(MAIN).tex

# Plain run: links (no pdfpc ?autostart&loop) for Acrobat/pympress/Windows.
# Ship $(MAIN)_windows.pdf together with the media/ folder.
windows:
	latexmk -jobname=$(MAIN)_windows -usepretex='\def\plainclips{}' $(MAIN).tex

# PowerPoint version: one picture per page + embedded, auto-looping clips.
# Python deps live in a local venv (.venv); needs ffmpeg/ffprobe on PATH.
VENV := .venv
$(VENV)/bin/python:
	python3 -m venv $(VENV)
	$(VENV)/bin/pip install -q pymupdf python-pptx

pptx: $(VENV)/bin/python
	$(VENV)/bin/python tools/pdf_to_pptx.py $(MAIN).pdf $(MAIN).pptx

watch:
	latexmk -pvc $(MAIN).tex

clean:
	latexmk -c
	latexmk -c -jobname=$(MAIN)_windows

distclean:
	latexmk -C
	latexmk -C -jobname=$(MAIN)_windows
