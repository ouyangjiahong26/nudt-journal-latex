MAIN ?= main
PYTHON ?= python3

.PHONY: all pdf docx figure clean

all: pdf docx

pdf:
	latexmk -xelatex -interaction=nonstopmode -halt-on-error $(MAIN).tex

docx:
	$(PYTHON) scripts/build-docx.py $(MAIN).tex -o $(MAIN).docx

figure:
	cd figures && xelatex -interaction=nonstopmode -halt-on-error curve.tex
	pdftoppm -png -r 300 -singlefile figures/curve.pdf figures/curve

clean:
	latexmk -C $(MAIN).tex
	rm -rf build $(MAIN).docx $(MAIN).layout.docx
