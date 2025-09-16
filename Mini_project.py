import tkinter as tk
from tkinter import filedialog, messagebox
import random
import re
import docx
import PyPDF2
from docx import Document
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

book_questions = []
book_name = ""
final_questions = []


#Text Extractors 
def extract_text_from_txt(file_path):
    with open(file_path, "r", encoding="utf-8") as f:
        return f.read()


def extract_text_from_docx(file_path):
    doc = docx.Document(file_path)
    return "\n".join([p.text for p in doc.paragraphs if p.text.strip()])


def extract_text_from_pdf(file_path):
    text = ""
    with open(file_path, "rb") as f:
        reader = PyPDF2.PdfReader(f)
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text


#ques

def create_questions_from_text(text):
    """Generate WH and Fill-in-the-blank questions (cleaned)."""
    questions = []

    # 1. Remove code-like lines
    cleaned_lines = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        if line.startswith(("#", "def ", "class ", "import ", "from ")):
            continue
        if line.lower().startswith(("html", "htm", "css", "js")):
            continue
        if any(ch in line for ch in "{}[]=()<>;*/\\"):  # looks like code
            continue
        cleaned_lines.append(line)

    cleaned_text = " ".join(cleaned_lines)

    # 2. Split into sentences
    sentences = re.split(r' *[\.\?!][\'"\)\]]* *', cleaned_text)

    for s in sentences:
        s = s.strip().replace("\n", " ")
        words = s.split()
        if len(words) < 5:
            continue

        # WH Questions
        if " is " in s:
            part = s.split(" is ")
            q = f"What is {part[0].strip()}?"
            questions.append(q)

        if " are " in s:
            part = s.split(" are ")
            q = f"What are {part[0].strip()}?"
            questions.append(q)

        # Fill-in-the-blank
        if len(words) > 6:
            blank_word = random.choice(words[1:-1])
            q = s.replace(blank_word, "______", 1)
            q = re.sub(r"\s+", " ", q).strip()
            questions.append(f"Fill in the blank: {q}")

    return questions


#gui
def set_book_name():
    """Set the book name."""
    global book_name
    name = book_name_entry.get().strip()
    if not name:
        messagebox.showerror("Error", "Please enter the book name!")
        return
    book_name = name
    messagebox.showinfo("Next Step", f"Book name set to: {book_name}\nNow upload the book file.")


def upload_book():
    """Upload and process book file."""
    global book_questions
    if not book_name:
        messagebox.showerror("Error", "Enter the book name first!")
        return

    file_path = filedialog.askopenfilename(
        title=f"Select {book_name} Book",
        filetypes=[("Book Files", "*.txt *.docx *.pdf")]
    )
    if not file_path:
        return

    if file_path.endswith(".txt"):
        text = extract_text_from_txt(file_path)
    elif file_path.endswith(".docx"):
        text = extract_text_from_docx(file_path)
    elif file_path.endswith(".pdf"):
        text = extract_text_from_pdf(file_path)
    else:
        messagebox.showerror("Error", "Unsupported file format!")
        return

    book_questions = create_questions_from_text(text)

    if not book_questions:
        messagebox.showerror("Error", f"No questions generated from {book_name}!")
    else:
        messagebox.showinfo("Success", f"{book_name} uploaded! Generated {len(book_questions)} questions.")


def generate_questions():
    """Generate random questions and show in text box."""
    global final_questions
    if not book_questions:
        messagebox.showerror("Error", "Please upload a book first!")
        return

    try:
        num = int(num_entry.get())
    except ValueError:
        messagebox.showerror("Error", "Enter a valid number of questions!")
        return

    if num <= 0:
        messagebox.showerror("Error", "Number must be greater than 0!")
        return

    num = min(num, len(book_questions))
    final_questions = random.sample(book_questions, num)

    # Show in output box
    output_box.delete(1.0, tk.END)
    output_box.insert(tk.END, f"📘 {book_name} Generated Question Paper ({num} Questions)\n\n")
    for i, q in enumerate(final_questions, 1):
        output_box.insert(tk.END, f"Q{i}. {q}\n\n")  # spacing between questions


def export_to_docx():
    if not final_questions:
        messagebox.showerror("Error", "Generate questions first!")
        return

    file_path = filedialog.asksaveasfilename(defaultextension=".docx",
                                             filetypes=[("Word Document", "*.docx")])
    if not file_path:
        return

    doc = Document()
    doc.add_heading(f"{book_name} Question Paper", level=1)

    for i, q in enumerate(final_questions, 1):
        doc.add_paragraph(f"Q{i}. {q}\n")

    doc.save(file_path)
    messagebox.showinfo("Success", f"Questions exported to {file_path}")


def export_to_pdf():
    if not final_questions:
        messagebox.showerror("Error", "Generate questions first!")
        return

    file_path = filedialog.asksaveasfilename(defaultextension=".pdf",
                                             filetypes=[("PDF File", "*.pdf")])
    if not file_path:
        return

    doc = SimpleDocTemplate(file_path)
    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph(f"{book_name} Question Paper", styles['Title']))
    elements.append(Spacer(1, 12))

    for i, q in enumerate(final_questions, 1):
        elements.append(Paragraph(f"Q{i}. {q}", styles['Normal']))
        elements.append(Spacer(1, 12))  # spacing between questions

    doc.build(elements)
    messagebox.showinfo("Success", f"Questions exported to {file_path}")


#gui
root = tk.Tk()
root.title("Smart Question Paper Generator")
root.geometry("750x600")

#Book Name
tk.Label(root, text="Enter Book Name:", font=("Arial", 12)).pack(pady=5)
book_name_entry = tk.Entry(root, font=("Arial", 12))
book_name_entry.pack(pady=5)

set_name_btn = tk.Button(root, text="✔️ Set Book Name", font=("Arial", 12), command=set_book_name)
set_name_btn.pack(pady=5)

#Upload
upload_btn = tk.Button(root, text="📖 Upload Book File (TXT/DOCX/PDF)", font=("Arial", 12), command=upload_book)
upload_btn.pack(pady=10)

#Number
tk.Label(root, text="Enter number of questions:", font=("Arial", 12)).pack(pady=5)
num_entry = tk.Entry(root, font=("Arial", 12))
num_entry.pack(pady=5)

#Generate
generate_btn = tk.Button(root, text="📝 Generate Questions", font=("Arial", 12), command=generate_questions)
generate_btn.pack(pady=10)

#Export Options
export_frame = tk.Frame(root)
export_frame.pack(pady=10)

export_docx_btn = tk.Button(export_frame, text="💾 Export to Word", font=("Arial", 12), command=export_to_docx)
export_docx_btn.grid(row=0, column=0, padx=10)

export_pdf_btn = tk.Button(export_frame, text="📄 Export to PDF", font=("Arial", 12), command=export_to_pdf)
export_pdf_btn.grid(row=0, column=1, padx=10)

# Output Box
output_box = tk.Text(root, font=("Arial", 12), wrap=tk.WORD, height=15)
output_box.pack(pady=10, padx=10, fill=tk.BOTH)

root.mainloop()
