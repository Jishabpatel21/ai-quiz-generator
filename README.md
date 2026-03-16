# 🧠 SmartQuiz AI Generator

An intelligent quiz generator that uses advanced Natural Language Processing (NLP) and Machine Learning to automatically create customized quizzes from your study materials.

## ✨ Features

- **📄 Multi-Format Support**: Upload PowerPoint (PPTX), PDF, Word (DOCX), or plain text files
- **🤖 AI-Powered Question Generation**: Automatically generates intelligent questions using NLP and TF-IDF algorithms
- **🎯 Multiple Question Types**: 
  - Multiple Choice Questions (MCQ)
  - True/False Questions
  - Mixed Mode (combination of both)
- **🔑 Key Topic Extraction**: Automatically identifies and displays key topics from your content
- **📊 Instant Feedback**: Get detailed scoring with correct/incorrect answer breakdown
- **💻 User-Friendly Interface**: Clean, modern Streamlit web interface
- **🎨 Interactive Experience**: Real-time quiz generation and evaluation

## 🛠️ Technologies Used

- **Python 3.x**
- **Streamlit**: Web application framework
- **NLTK**: Natural Language Processing
- **scikit-learn**: Machine Learning (TF-IDF, cosine similarity)
- **python-pptx**: PowerPoint file processing
- **PyPDF2**: PDF file processing
- **python-docx**: Word document processing
- **NumPy**: Numerical computations

## 📋 Prerequisites

- Python 3.7 or higher
- Virtual environment (venv)
- Windows OS (for batch file execution)

## 🚀 Installation

1. **Clone or download this repository**

2. **Create a virtual environment**:
   ```bash
   python -m venv .venv
   ```

3. **Activate the virtual environment**:
   ```bash
   .venv\Scripts\activate
   ```

4. **Install required dependencies**:
   ```bash
   pip install streamlit nltk scikit-learn python-pptx PyPDF2 python-docx numpy
   ```

5. **Download required NLTK data** (will be done automatically on first run):
   - punkt tokenizer
   - punkt_tab tokenizer
   - stopwords corpus

## 💡 Usage

### Method 1: Using Batch File (Windows)

Simply double-click `run_app.bat` or run:
```bash
run_app.bat
```

### Method 2: Using Command Line

1. Activate the virtual environment:
   ```bash
   .venv\Scripts\activate
   ```

2. Run the Streamlit application:
   ```bash
   streamlit run app.py
   ```

3. The application will open in your default web browser at `http://localhost:8501`

### Stopping the Application

- Close the terminal window, or
- Press `Ctrl+C` in the terminal, or
- Use `stop_app.bat` if available

## 📖 How to Use the Application

1. **Choose Input Method**:
   - **Upload File**: Select a PPTX, PDF, DOCX, or TXT file from your computer
   - **Enter Text**: Paste your study material directly into the text area

2. **Configure Quiz Settings**:
   - Select the number of questions (5-20)
   - Choose question type:
     - Mixed (MCQ + True/False)
     - Multiple Choice Only
     - True/False Only

3. **Generate Quiz**:
   - Click the "🎯 Generate Quiz" button
   - Wait for the AI to process your content
   - View the automatically detected key topics

4. **Take the Quiz**:
   - Answer each question by selecting an option
   - Click "✅ Submit Quiz" when finished

5. **View Results**:
   - See your score and percentage
   - Review detailed feedback for each question
   - See correct answers for questions you got wrong
   - Generate a new quiz to practice more

## 🧪 How It Works

1. **Text Extraction**: Extracts text from uploaded files using format-specific parsers
2. **Preprocessing**: 
   - Tokenizes text into sentences and words
   - Removes stopwords (common words like "the", "is", etc.)
   - Applies Porter Stemming for word normalization
3. **Topic Extraction**: Uses TF-IDF (Term Frequency-Inverse Document Frequency) to identify key topics
4. **Question Generation**:
   - **MCQ**: Identifies key entities/concepts and creates fill-in-the-blank style questions
   - **True/False**: Either uses original sentences or modifies them to create false statements
5. **Scoring**: Compares user answers with correct answers and provides instant feedback

## 📁 Project Structure

```
AI quiz generator/
│
├── app.py                    # Main Streamlit application
├── ai quiz gerator.py        # Core quiz generation logic (standalone version)
├── run_app.bat              # Windows batch file to run the app
├── stop_app.bat             # Windows batch file to stop the app
├── README.md                # This file
└── .venv/                   # Virtual environment (created during setup)
```

## 🔧 Configuration

The application uses the following default settings:
- **Port**: 8501
- **Question Range**: 5-20 questions
- **Max Topics**: 5 key topics extracted
- **TF-IDF Features**: Based on content size

## 🐛 Troubleshooting

### NLTK Data Not Found
If you encounter NLTK data errors, run in Python:
```python
import nltk
nltk.download('punkt')
nltk.download('punkt_tab')
nltk.download('stopwords')
```

### Port Already in Use
If port 8501 is already in use, modify the `run_app.bat` file to use a different port:
```batch
%STREAMLIT_EXE% run app.py --server.port 8502
```

### File Upload Issues
- Ensure files are not password-protected
- Check that files contain actual text content (not scanned images)
- Try different file formats if one doesn't work

## 🎯 Best Practices

- **Quality Content**: Better input content generates better questions
- **Length**: Aim for at least 500 words of content for best results
- **Structure**: Well-structured content (headings, paragraphs) produces better topic extraction
- **File Format**: Text-based PDFs work better than scanned images

## 🔜 Future Enhancements

- Support for image-based PDFs (OCR)
- Export quiz to PDF or Word format
- Save and load quiz history
- Difficulty level selection
- Custom question templates
- Multi-language support
- Answer explanations

## 📝 License

This project is open source and available for educational purposes.

## 🤝 Contributing

Contributions, issues, and feature requests are welcome! Feel free to check issues page.

## 👨‍💻 Author

Created with ❤️ for better learning experiences

## 🙏 Acknowledgments

- NLTK team for natural language processing tools
- Streamlit for the amazing web framework
- Python community for excellent libraries

---

**Happy Learning! 🎓**
