import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import spacy
from docx import Document
import pdfplumber
from docx.enum.text import WD_COLOR_INDEX
from fpdf import FPDF
import os
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import itertools


def createNERPipeline():  # this pipeline uses a rule based approach
    nlp = spacy.blank("en")
    nlp.add_pipe("sentencizer")     # for sentence boundaries
    ruler = nlp.add_pipe("entity_ruler")
    patterns = [
        {
            "label": "LAW_FIRM",
            "pattern": [
                {"IS_TITLE": True, "OP": "+"},
                {"LOWER": "&", "OP": "?"},
                {"IS_TITLE": True, "OP": "+"},
                {"LOWER": {"REGEX": "llp|legal|advisors|law|firm|attorneys"}},
            ],
        },
        {
            "label": "LEGAL_CASE",
            "pattern": [
                {"IS_TITLE": True, "OP": "+"},
                {"LOWER": {"REGEX": "v|v\\.|vs|vs\\.|versus"}},
                {"IS_TITLE": True, "OP": "+"},
            ],
        },
        {
            "label": "REGULATORY_AUTHORITY",
            "pattern": [{"LOWER": {"REGEX": "(securities|financial|exchange|commerce|commission|authority|agency)"}}],
        },
        {
            "label": "STATUTE",
            "pattern": [
                {"IS_TITLE": True, "OP": "+"},
                {"LOWER": {"REGEX": "(act|bill|code)"}},
                {"TEXT": {"REGEX": r"\([A-Z]{2,}\)"}, "OP": "?"},
            ],
        },
        {
            "label": "CONTRACT",
            "pattern": [
                {"LOWER": {"REGEX": "agreement"}},
                {"TEXT": {"REGEX": r"\([A-Z]{2,}\)"}, "OP": "?"},
            ],
        },
        {
            "label": "JURISDICTION",
            "pattern": [{"LOWER": {"REGEX": "jurisdictions?"}}],
        },
        {
            "label": "DEFENDANT",
            "pattern": [{"LOWER": "defendant"}],
        },
        {
            "label": "PLAINTIFF",
            "pattern": [{"LOWER": "plaintiff"}],
        },
        {
            "label": "LEGAL_TERM",
            "pattern": [{"LOWER": {"REGEX": "(habeas|corpus|prima|facie|estoppel|tort|subpoena|lien|jurisprudence)"}}],
        },
        {
            "label": "COMPLIANCE_REGULATION",
            "pattern": [{"LOWER": {"REGEX": "(general|data|privacy|protection|compliance)"}}],
        },
        {
            "label": "PENALTY",
            "pattern": [{"LOWER": {"REGEX": "(fine|fines|penalty|penalties)"}}],
        },
        {
            "label": "LICENSE",
            "pattern": [{"LOWER": {"REGEX": "(license|licence|bar|admission)"}}],
        },
        {
            "label": "AGREEMENT_TYPE",
            "pattern": [{"LOWER": {"REGEX": "(partnership|lease|service|employment|purchase)"}}],
        },
        {
            "label": "COURT",
            "pattern": [{"LOWER": {"REGEX": "courts?"}}],
        },
        {
            "label": "LEGISLATION",
            "pattern": [
                {"IS_TITLE": True, "OP": "{2,}"},
                {"LOWER": {"REGEX": "(act|bill|law|code)"}},
                {"TEXT": {"REGEX": r"\([A-Z]{2,}\)"}, "OP": "?"},
            ],
        },
        {
            "label": "LEGAL_ENTITY",
            "pattern": [{"LOWER": "limited"}, {"LOWER": "liability"}, {"LOWER": "company"}],
        },
        {
            "label": "INTELLECTUAL_PROPERTY",
            "pattern": [
                {"LOWER": {"REGEX": "(?i)(patent|copyright|trademark)"}},
                {"LOWER": {"REGEX": "(?i)no"}},
                {"IS_PUNCT": True, "OP": "?"},
                {"TEXT": {"REGEX": "^[0-9]+$"}},
            ],
        },
        {
            "label": "DISPUTE",
            "pattern": [{"LOWER": "breach"}, {"LOWER": "of"}, {"LOWER": "contract"}, {"LOWER": "lawsuit"}],
        },
        {
            "label": "INVESTIGATION",
            "pattern": [{"LOWER": "investigation"}],
        },
        {
            "label": "COMPLIANCE_OFFICER",
            "pattern": [{"LOWER": "compliance"}, {"LOWER": "officer"}],
        },
        {
            "label": "JUDGE",
            "pattern": [{"LOWER": "judge"}, {"IS_TITLE": True}, {"IS_TITLE": True, "OP": "?"}],
        },
        {
            "label": "DATE",
            "pattern": [
                {"IS_ALPHA": True, "IS_TITLE": True},
                {"TEXT": {"REGEX": r"^\d{1,2}$"}},
                {"IS_PUNCT": True, "OP": "?"},
                {"TEXT": {"REGEX": r"^\d{4}$"}},
            ],
        },
    ]
    ruler.add_patterns(patterns)
    return nlp


class legalNERGUI:
    def __init__(self, root, nlp):
        self.root = root
        self.root.title("Legal NER Tool")
        self.nlp = nlp
        self.filepath = None

        # colors for entities
        self.label_colors = {
            "LAW_FIRM": "#FFD700",
            "LEGAL_CASE": "#ADFF2F",
            "REGULATORY_AUTHORITY": "#00FA9A",
            "STATUTE": "#FFB6C1",
            "CONTRACT": "#87CEFA",
            "JURISDICTION": "#FFE4C4",
            "DEFENDANT": "#FFA07A",
            "PLAINTIFF": "#E6E6FA",
            "LEGAL_TERM": "#90EE90",
            "COMPLIANCE_REGULATION": "#DA70D6",
            "PENALTY": "#F08080",
            "LICENSE": "#F0E68C",
            "AGREEMENT_TYPE": "#B0C4DE",
            "COURT": "#FFDAB9",
            "LEGISLATION": "#AFEEEE",
            "LEGAL_ENTITY": "#D8BFD8",
            "INTELLECTUAL_PROPERTY": "#FFC0CB",
            "DISPUTE": "#FFDEAD",
            "INVESTIGATION": "#D3D3D3",
            "COMPLIANCE_OFFICER": "#00CED1",
            "JUDGE": "#FFFF00",
            "DATE": "#7FFFD4",
        }
        self.all_labels = list(self.label_colors.keys())
        self.label_vars = {}

        # checkbox frame with color coding to the side
        checkbox_frame = tk.Frame(self.root)
        checkbox_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5, pady=5)
        for label in self.all_labels:
            var = tk.BooleanVar(value=True)
            self.label_vars[label] = var
            entry_frame = tk.Frame(checkbox_frame)
            entry_frame.pack(anchor=tk.W, fill=tk.X, pady=1)
            cb = ttk.Checkbutton(entry_frame, text=label, variable=var, onvalue=True, offvalue=False)
            cb.pack(side=tk.LEFT)
            color_block = tk.Label(entry_frame, background=self.label_colors[label],
                                   width=2, height=1, relief="groove")
            color_block.pack(side=tk.LEFT, padx=5)

        # text areas and buttons
        right_frame = tk.Frame(self.root)
        right_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        text_frame = tk.Frame(right_frame)
        text_frame.pack(fill=tk.BOTH, expand=True)
        original_label_frame = tk.LabelFrame(text_frame, text="Original Text")
        original_label_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.original_text_widget = tk.Text(original_label_frame, wrap="word", width=40, height=25)
        self.original_text_widget.pack(fill=tk.BOTH, expand=True)
        annotated_label_frame = tk.LabelFrame(text_frame, text="Annotated Text")
        annotated_label_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.annotated_text_widget = tk.Text(annotated_label_frame, wrap="word", width=40, height=25)
        self.annotated_text_widget.pack(fill=tk.BOTH, expand=True)
        button_frame = tk.Frame(right_frame)
        button_frame.pack(fill=tk.X)
        open_btn = ttk.Button(button_frame, text="Open", command=self.openFile)
        open_btn.pack(side=tk.LEFT, padx=5, pady=5)
        analyze_btn = ttk.Button(button_frame, text="Analyze", command=self.runNERandHighlight)
        analyze_btn.pack(side=tk.LEFT, padx=5, pady=5)
        save_btn = ttk.Button(button_frame, text="Save", command=self.saveFile)
        save_btn.pack(side=tk.LEFT, padx=5, pady=5)
        clear_btn = ttk.Button(button_frame, text="Clear Highlights", command=self.clearHighlights)
        clear_btn.pack(side=tk.LEFT, padx=5, pady=5)
        clear_text_btn = ttk.Button(button_frame, text="Clear Text", command=self.clearText)
        clear_text_btn.pack(side=tk.LEFT, padx=5, pady=5)
        stat_btn = ttk.Button(button_frame, text="STAT", command=self.showStatistics)
        stat_btn.pack(side=tk.LEFT, padx=5, pady=5)
        tooltip_btn = ttk.Button(button_frame, text="Toggle Tooltips", command=self.toggleTooltips)
        tooltip_btn.pack(side=tk.LEFT, padx=5, pady=5)
        self.show_tooltips = False
        self.tooltip = None

    def openFile(self):
        file_path = filedialog.askopenfilename(
            title="Open File",
            filetypes=[
                ("All Supported Files", "*.docx *.pdf"),
                ("Word Documents", "*.docx"),
                ("PDF Files", "*.pdf"),
                ("All Files", "*.*"),
            ]
        )
        if not file_path:
            return
        self.filepath = file_path
        self.original_text_widget.delete("1.0", tk.END)
        self.annotated_text_widget.delete("1.0", tk.END)
        if file_path.endswith(".docx"):
            doc = Document(file_path)
            text = "\n".join([para.text for para in doc.paragraphs])
        elif file_path.endswith(".pdf"):
            with pdfplumber.open(file_path) as pdf:
                pages_text = []
                for page in pdf.pages:
                    extracted = page.extract_text()
                    if extracted:
                        pages_text.append(extracted)
                text = "\n".join(pages_text)
        else:
            messagebox.showerror("Error", "Unsupported file format")
            return
        self.original_text_widget.insert(tk.END, text)
        self.annotated_text_widget.insert(tk.END, text)

    def runNERandHighlight(self):
        input_text = self.original_text_widget.get("1.0", tk.END)
        self.annotated_text_widget.delete("1.0", tk.END)
        self.annotated_text_widget.insert(tk.END, input_text)
        doc = self.nlp(input_text)
        self.clearHighlights()
        for ent in doc.ents:
            if ent.label_ in self.label_vars and self.label_vars[ent.label_].get():
                color = self.label_colors.get(ent.label_, "#FFFF00")
                tag_name = f"tag_{ent.label_}"
                self.annotated_text_widget.tag_config(tag_name, background=color)
                start_index = f"1.0+{ent.start_char}c"
                end_index = f"1.0+{ent.end_char}c"
                self.annotated_text_widget.tag_add(tag_name, start_index, end_index)

    def clearHighlights(self):
        for label in self.all_labels:
            tag_name = f"tag_{label}"
            self.annotated_text_widget.tag_remove(tag_name, "1.0", tk.END)

    def clearText(self):
        self.original_text_widget.delete("1.0", tk.END)
        self.annotated_text_widget.delete("1.0", tk.END)

    def saveFile(self):
        save_path = filedialog.asksaveasfilename(
            defaultextension="",
            filetypes=[("Word Document", "*.docx"), ("PDF File", "*.pdf")]
        )
        if not save_path:
            return
        text_content = self.annotated_text_widget.get("1.0", tk.END).strip()
        doc_nlp = self.nlp(text_content)
        if save_path.endswith(".docx"):
            self.saveAsDocx(save_path, doc_nlp, text_content)
        elif save_path.endswith(".pdf"):
            self.saveAsPdf(save_path, doc_nlp, text_content)
        messagebox.showinfo("Success", f"File saved successfully: {save_path}")

    def saveAsDocx(self, save_path, doc_nlp, text_content):
        doc = Document()
        para = doc.add_paragraph()
        i = 0
        for ent in doc_nlp.ents:
            if i < ent.start_char:
                normal_text = text_content[i:ent.start_char]
                para.add_run(normal_text)
            entity_text = text_content[ent.start_char:ent.end_char]
            entity_run = para.add_run(entity_text)
            if ent.label_ in self.label_colors:
                entity_run.font.highlight_color = self.get_word_highlight_color(ent.label_)
            i = ent.end_char
        if i < len(text_content):
            para.add_run(text_content[i:])
        doc.save(save_path)

    def saveAsPdf(self, save_path, doc_nlp, text_content):
        try:
            pdf = FPDF()
            pdf.set_auto_page_break(auto=True, margin=15)
            pdf.add_page()
            pdf.set_font("Arial", size=12)
            pdf_directory = os.path.dirname(save_path)
            if pdf_directory and not os.path.exists(pdf_directory):
                os.makedirs(pdf_directory)
            i = 0
            for ent in doc_nlp.ents:
                if i < ent.start_char:
                    normal_segment = text_content[i:ent.start_char]
                    if normal_segment.strip():
                        pdf.set_text_color(0, 0, 0)
                        pdf.multi_cell(0, 5, normal_segment)
                entity_segment = text_content[ent.start_char:ent.end_char]
                if entity_segment.strip():
                    r, g, b = self.hex_to_rgb(self.label_colors.get(ent.label_, "#FF0000"))
                    pdf.set_text_color(r, g, b)
                    pdf.multi_cell(0, 5, entity_segment)
                i = ent.end_char
            if i < len(text_content):
                remainder_segment = text_content[i:]
                pdf.set_text_color(0, 0, 0)
                pdf.multi_cell(0, 5, remainder_segment)
            pdf.output(save_path)
        except Exception as e:
            messagebox.showerror("Error", f"An error occurred while saving the PDF:\n{e}")

    def get_word_highlight_color(self, label):
        highlight_map = {
            "LAW_FIRM": WD_COLOR_INDEX.YELLOW,
            "LEGAL_CASE": WD_COLOR_INDEX.BRIGHT_GREEN,
            "REGULATORY_AUTHORITY": WD_COLOR_INDEX.TURQUOISE,
            "STATUTE": WD_COLOR_INDEX.PINK,
            "CONTRACT": WD_COLOR_INDEX.GRAY_25,
            "JURISDICTION": WD_COLOR_INDEX.GRAY_25,
            "DEFENDANT": WD_COLOR_INDEX.RED,
            "PLAINTIFF": WD_COLOR_INDEX.DARK_YELLOW,
            "LEGAL_TERM": WD_COLOR_INDEX.BRIGHT_GREEN,
            "COMPLIANCE_REGULATION": WD_COLOR_INDEX.BLUE,
            "PENALTY": WD_COLOR_INDEX.RED,
            "LICENSE": WD_COLOR_INDEX.TURQUOISE,
            "AGREEMENT_TYPE": WD_COLOR_INDEX.PINK,
            "COURT": WD_COLOR_INDEX.GRAY_50,
            "LEGISLATION": WD_COLOR_INDEX.PINK,
            "LEGAL_ENTITY": WD_COLOR_INDEX.DARK_BLUE,
            "INTELLECTUAL_PROPERTY": WD_COLOR_INDEX.VIOLET,
            "DISPUTE": WD_COLOR_INDEX.RED,
            "INVESTIGATION": WD_COLOR_INDEX.GRAY_50,
            "COMPLIANCE_OFFICER": WD_COLOR_INDEX.TURQUOISE,
            "JUDGE": WD_COLOR_INDEX.GRAY_25,
            "DATE": WD_COLOR_INDEX.BLUE,
        }
        return highlight_map.get(label, WD_COLOR_INDEX.YELLOW)

    def hex_to_rgb(self, hex_color):
        hex_color = hex_color.lstrip('#')
        if len(hex_color) == 3:
            hex_color = ''.join([ch * 2 for ch in hex_color])
        r, g, b = tuple(int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
        return r, g, b

    def toggleTooltips(self):
        self.show_tooltips = not self.show_tooltips
        if self.show_tooltips:
            self.annotated_text_widget.bind("<Motion>", self.showTooltip)
            self.annotated_text_widget.bind("<Leave>", self.hideTooltip)
        else:
            self.annotated_text_widget.unbind("<Motion>")
            self.hideTooltip(None)

    def showTooltip(self, event):       # TOGGLING TOOLTIPS SHOWS THE ENTITY TYPE IF YOU HOVER OVER A TAGGED ENTITY
        index = self.annotated_text_widget.index("@%s,%s" % (event.x, event.y))
        tags = self.annotated_text_widget.tag_names(index)
        for tag in tags:
            if tag.startswith("tag_"):
                entity_label = tag.replace("tag_", "")
                if self.tooltip is None:
                    self.tooltip = tk.Toplevel(self.annotated_text_widget)
                    self.tooltip.wm_overrideredirect(True)
                    label = tk.Label(self.tooltip, text=entity_label, background="lightyellow",
                                     relief="solid", borderwidth=1)
                    label.pack()
                else:
                    for child in self.tooltip.winfo_children():
                        child.config(text=entity_label)
                self.tooltip.wm_geometry("+%d+%d" % (event.x_root + 10, event.y_root + 10))
                return
        self.hideTooltip(None)

    def hideTooltip(self, event):
        if self.tooltip is not None:
            self.tooltip.destroy()
            self.tooltip = None

    def showStatistics(self):
        text = self.original_text_widget.get("1.0", tk.END)
        if not text.strip():
            messagebox.showinfo("No Text", "Please load or enter text first.")
            return

        doc = self.nlp(text)
        tokens = list(doc)
        token_count = len(tokens)
        sentences = list(doc.sents)
        sentence_count = len(sentences)
        sentence_lengths = [len(list(sent)) for sent in sentences]
        avg_sentence_length = sum(sentence_lengths) / sentence_count if sentence_count > 0 else 0

        # enetiy count and density calculation
        entity_counts = {}
        for ent in doc.ents:
            entity_counts[ent.label_] = entity_counts.get(ent.label_, 0) + 1
        total_entities = sum(entity_counts.values())
        entity_density = total_entities / token_count if token_count > 0 else 0

        # frequecny of enttity co-occurence
        cooccurrence_counts = {}
        for sent in sentences:
            ents_in_sent = list(set(ent.label_ for ent in sent.ents))
            if len(ents_in_sent) > 1:
                for combo in itertools.combinations(sorted(ents_in_sent), 2):
                    cooccurrence_counts[combo] = cooccurrence_counts.get(combo, 0) + 1

        stats_win = tk.Toplevel(self.root)
        stats_win.title("Document Statistics")
        text_frame = tk.Frame(stats_win)
        text_frame.pack(side=tk.TOP, fill=tk.X, padx=5, pady=5)
        tk.Label(text_frame, text=f"Token Count: {token_count}").pack(anchor="w")
        tk.Label(text_frame, text=f"Sentence Count: {sentence_count}").pack(anchor="w")
        tk.Label(text_frame, text=f"Average Sentence Length: {avg_sentence_length:.2f} tokens").pack(anchor="w")
        tk.Label(text_frame, text=f"Total Entities: {total_entities}").pack(anchor="w")
        tk.Label(text_frame, text=f"Entity Density: {entity_density:.4f} entities per token").pack(anchor="w")

        notebook = ttk.Notebook(stats_win)
        notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # graph 1 entity type distribution
        fig1 = plt.Figure(figsize=(4, 4))
        ax1 = fig1.add_subplot(111)
        if entity_counts:
            labels = list(entity_counts.keys())
            sizes = list(entity_counts.values())
            ax1.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90)
            ax1.set_title("Entity Types Distribution")
        else:
            ax1.text(0.5, 0.5, 'No Entities Found', horizontalalignment='center')
        tab1 = tk.Frame(notebook)
        canvas1 = FigureCanvasTkAgg(fig1, master=tab1)
        canvas1.draw()
        canvas1.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        notebook.add(tab1, text="Entity Distribution")

        # graph 2: sentence length distribution
        fig2 = plt.Figure(figsize=(4, 4))
        ax2 = fig2.add_subplot(111)
        if sentence_lengths:
            bins = range(min(sentence_lengths), max(sentence_lengths) + 2)
            ax2.hist(sentence_lengths, bins=bins)
            ax2.set_title("Sentence Length Distribution")
            ax2.set_xlabel("Sentence Length (tokens)")
            ax2.set_ylabel("Frequency")
        else:
            ax2.text(0.5, 0.5, 'No Sentences Found', horizontalalignment='center')
        tab2 = tk.Frame(notebook)
        canvas2 = FigureCanvasTkAgg(fig2, master=tab2)
        canvas2.draw()
        canvas2.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        notebook.add(tab2, text="Sentence Length")

        # graph 3 entity co-occurence
        fig3 = plt.Figure(figsize=(4, 4))
        ax3 = fig3.add_subplot(111)
        if cooccurrence_counts:
            sorted_cooccurrences = sorted(cooccurrence_counts.items(), key=lambda x: x[1], reverse=True)[:10]
            labels = [f"{pair[0]} & {pair[1]}" for pair, count in sorted_cooccurrences]
            counts = [count for pair, count in sorted_cooccurrences]
            ax3.bar(labels, counts)
            ax3.set_title("Entity Co-occurrence Frequency")
            ax3.set_ylabel("Frequency")
            ax3.tick_params(axis='x', rotation=45)
        else:
            ax3.text(0.5, 0.5, 'No Co-occurrences Found', horizontalalignment='center')
        tab3 = tk.Frame(notebook)
        canvas3 = FigureCanvasTkAgg(fig3, master=tab3)
        canvas3.draw()
        canvas3.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        notebook.add(tab3, text="Co-occurrence")

        # graph 4: entity density
        fig4 = plt.Figure(figsize=(4, 4))
        ax4 = fig4.add_subplot(111)
        if token_count > 0:
            non_entity_tokens = token_count - total_entities
            labels = ['Entities', 'Other Tokens']
            sizes = [total_entities, non_entity_tokens]
            ax4.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90)
            ax4.set_title("Entity Density")
        else:
            ax4.text(0.5, 0.5, 'No Tokens Found', horizontalalignment='center')
        tab4 = tk.Frame(notebook)
        canvas4 = FigureCanvasTkAgg(fig4, master=tab4)
        canvas4.draw()
        canvas4.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        notebook.add(tab4, text="Entity Density")


if __name__ == "__main__":
    nlp = createNERPipeline()
    root = tk.Tk()
    app = legalNERGUI(root, nlp)
    root.mainloop()
