# 📄 AI to Word Converter

![Python Version](https://img.shields.io/badge/python-3.8%2B-blue.svg)
![License](https://img.shields.io/badge/license-MIT-green.svg)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)

**A powerful desktop application that seamlessly converts text from AI assistants (ChatGPT, Claude, Gemini) into beautifully formatted Microsoft Word (.docx) files. Now featuring full rich text support.**

---

## ✨ Key Features

* **🆕 Rich Text Preservation:** Keep bold, italic, underline, fonts, and colors completely intact when copying from web browsers or AI interfaces.
* **📐 Advanced Math & LaTeX Support:** Full rendering for mathematical formulas (inline `$...$` and display `$$...$$`), plus auto-conversion of MathType symbols (×, ÷, α, β, ∫, ∑).
* **🧹 Smart Artifact Cleanup:** Automatically removes AI artifacts like ` ```markdown ` blocks and code fences for a clean, professional document.
* **👁️ Live Real-Time Preview:** View your document via an HTML preview window with MathJax rendering before exporting.
* **🎨 Custom Template Manager:** Create, save, and apply custom document styles (fonts, colors, line spacing) or use pre-built academic templates.
* **🌐 Bilingual Support:** Built-in help guides available in both Vietnamese and English (Press F1).

---

## 🚀 Quick Start

### Prerequisites
* Python 3.8 or higher
* [Pandoc](https://pandoc.org/installing.html) (Required for Word conversion)

### Installation

```bash
# 1. Clone the repository
git clone https://github.com/nmbao-hcmus/AItoWord.git

# 2. Navigate to the directory
cd AItoWord

# 3. Install required dependencies
pip install -r requirements.txt

# 4. Run the application
python AItoWord.py
```
## 📖 Usage Guide

### Method 1: Rich Text (Recommended)
1. Copy formatted text directly from ChatGPT, Claude, or any web interface.
2. Click **📋 Paste Rich** (or press `Ctrl+Shift+V`).
3. Review the detected styles in the "Style info" panel.
4. Click **⚡ PROCESS ALL** to clean artifacts and format math equations.
5. Click **🚀 CONVERT TO WORD** and choose your save location.

### Method 2: Plain Text & Manual Fixing
1. Copy AI-generated text.
2. Click **📋 Paste** (or press `Ctrl+V`).
3. Use the dedicated processing buttons to clean artifacts, fix LaTeX, or format tables.
4. Click **🚀 CONVERT TO WORD**.

---

## ⌨️ Keyboard Shortcuts

| Shortcut | Action |
| :--- | :--- |
| `F1` | Open help dialog (Bilingual) |
| `Ctrl+V` | Paste plain text |
| `Ctrl+Shift+V` | Paste rich text (Preserve formatting) |
| `Ctrl+S` | Quick convert and save to Word |

---

## 🎯 Use Cases

* **Students:** Format AI-assisted essays, homework, and research papers easily.
* **Educators:** Quickly generate perfectly styled lesson plans and exam papers.
* **Researchers:** Export academic content with complex LaTeX equations seamlessly.
* **Professionals & Writers:** Convert AI drafts into ready-to-share business reports and documentation.

---

## 🐛 Troubleshooting

| Common Problem | Solution |
| :--- | :--- |
| **"Pandoc not found"** | Install Pandoc from [pandoc.org](https://pandoc.org) and ensure it is in your system PATH. |
| **"Clipboard empty"** | Ensure you have copied text before clicking paste. |
| **Math not rendering** | Check your LaTeX syntax and ensure you are using standard `$...$` delimiters. |
| **Formatting lost** | Use "Paste Rich" instead of regular paste, and enable "Use HTML" in settings. |

> **Note:** If you encounter further issues, check the **Log Console** at the bottom of the application for detailed debug messages.

---

## 🛠️ Building Executable (Optional)

If you want to package the app into a standalone `.exe` file for Windows:

```bash
pip install pyinstaller

pyinstaller --onefile --windowed \
  --add-data "template.docx:." \
  --icon=icon.ico \
  AItoWord.py
