# 📊 Excel to PowerPoint Automator 🚀

> **Vibe Coded with Antigravity** — *"Because manually copy-pasting is so 2024."*

## 🤔 What is this?
This is a Python automation tool that takes a raw Excel file full of partner data and magically transforms it into a beautiful, formatted PowerPoint presentation. It’s concise, robust, and saves you from the infinite loop of data entry.

It handles:
- **Slide Duplication**: Creates a unique slide for every partner found in the Excel sheet.
- **Smart Replacement**: Swaps out placeholders (like `<<Partner>>` and `<PE_1>`) with real data, while keeping your specific font styles intact.
- **Formatting Preservation**: Keeps your bold fonts bold and your layouts crisp (thanks to some serious regex gymnastics).
- **Auto-Cleanup**: If data is missing for a bullet point, it nukes the entire line. No awkward empty leftovers.

## 🛠️ How to Use

### 1. The Setup
Make sure you have Python installed. Then, install the required libraries:
```bash
pip install -r requirements.txt
```

### 2. The Data
The script expects two files in the root directory:
- **Excel Input** (`partners_data.xlsx`): Must contain columns `Field` (Partner Name), `Field.1` (Placeholder Key), `Text`, `Value 1`, and `Value 2`.
- **PowerPoint Template** (`MSL partners budget 2026.pptx`): Your master slide deck.

### 3. The Magic
Run the script and watch the terminal go brrr:
```bash
python main.py
```
You'll get a hot-and-fresh `output_presentation.pptx` ready for your meeting.

## 🧪 Testing
Want to take it for a spin without messing up your real budget? We included a helper script to generate sample data:
```bash
python create_sample_excel.py
```

## 🤖 The "Vibe Coding" Story
This entire project was **Vibe Coded** with **Antigravity** by the Google DeepMind team. 
I literally just described what I wanted ("fix the formats!", "remove the empty lines!"), and the AI agents swarmed out and built it.

### Big Thank You to Google 🧠✨
A massive shoutout to the Google DeepMind team. The AI wrote the logic that maps Excel rows to PowerPoint XML relationships without corrupting the file—which is honestly more than I can say for most human attempts at parsing XML.

*Generated with ❤️ and 🤖.*

## 📄 License
MIT License. Go wild.
