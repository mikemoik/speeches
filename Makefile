MAIN := main

.PHONY: all windows watch clean distclean

all:
	latexmk $(MAIN).tex

# Plain run: links (no pdfpc ?autostart&loop) for Acrobat/pympress/Windows.
# Ship $(MAIN)_windows.pdf together with the media/ folder.
windows:
	latexmk -jobname=$(MAIN)_windows -usepretex='\def\plainclips{}' $(MAIN).tex

watch:
	latexmk -pvc $(MAIN).tex

clean:
	latexmk -c
	latexmk -c -jobname=$(MAIN)_windows

distclean:
	latexmk -C
	latexmk -C -jobname=$(MAIN)_windows
