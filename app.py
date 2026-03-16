import streamlit as st
import os
import re
import numpy as np
from typing import List, Dict, Tuple, Any
from collections import defaultdict
import nltk
from nltk.tokenize import sent_tokenize, word_tokenize
from nltk.corpus import stopwords
from nltk.stem import PorterStemmer
import random
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
from pptx import Presentation
import PyPDF2
from docx import Document
import warnings
import tempfile
warnings.filterwarnings('ignore')

# Download required NLTK data
try:
    nltk.data.find('tokenizers/punkt')
except LookupError:
    nltk.download('punkt')

try:
    nltk.data.find('tokenizers/punkt_tab')
except LookupError:
    nltk.download('punkt_tab')

try:
    nltk.data.find('corpora/stopwords')
except LookupError:
    nltk.download('stopwords')

class MultiFormatTextExtractor:
    """
    Handles text extraction from multiple file formats
    """
    
    @staticmethod
    def extract_from_pptx(file_path: str) -> List[str]:
        """
        Extract text from PowerPoint presentation
        """
        try:
            prs = Presentation(file_path)
            slides_text = []
            
            for slide in prs.slides:
                slide_text = []
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        slide_text.append(shape.text.strip())
                if slide_text:
                    slides_text.append(" ".join(slide_text))
            
            return slides_text
        except Exception as e:
            raise Exception(f"Error reading PPTX file: {e}")
    
    @staticmethod
    def extract_from_pdf(file_path: str) -> List[str]:
        """
        Extract text from PDF file
        """
        try:
            slides_text = []
            with open(file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                
                for page_num in range(len(pdf_reader.pages)):
                    page = pdf_reader.pages[page_num]
                    text = page.extract_text()
                    
                    if text.strip():
                        lines = text.split('\n')
                        current_slide = []
                        
                        for line in lines:
                            line = line.strip()
                            if line:
                                if (line.isupper() and len(line) < 100) or len(current_slide) > 15:
                                    if current_slide:
                                        slides_text.append(" ".join(current_slide))
                                        current_slide = []
                                current_slide.append(line)
                        
                        if current_slide:
                            slides_text.append(" ".join(current_slide))
            
            return slides_text
        except Exception as e:
            raise Exception(f"Error reading PDF file: {e}")
    
    @staticmethod
    def extract_from_docx(file_path: str) -> List[str]:
        """
        Extract text from Word document
        """
        try:
            doc = Document(file_path)
            slides_text = []
            current_section = []
            
            for para in doc.paragraphs:
                text = para.text.strip()
                if text:
                    if para.style.name.startswith('Heading') or len(current_section) > 10:
                        if current_section:
                            slides_text.append(" ".join(current_section))
                            current_section = []
                    current_section.append(text)
            
            if current_section:
                slides_text.append(" ".join(current_section))
            
            return slides_text
        except Exception as e:
            raise Exception(f"Error reading DOCX file: {e}")
    
    @staticmethod
    def extract_from_txt(file_path: str) -> List[str]:
        """
        Extract text from plain text file
        """
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                content = file.read()
                paragraphs = [p.strip() for p in content.split('\n\n') if p.strip()]
                return paragraphs if paragraphs else [content]
        except Exception as e:
            raise Exception(f"Error reading TXT file: {e}")

class SmartQuizAI:
    """
    Advanced AI-based quiz generator with multiple question types
    """
    
    def __init__(self, slides_text: List[str] = None):
        self.slides_text = slides_text or []
        self.all_text = " ".join(self.slides_text)
        self.sentences = sent_tokenize(self.all_text)
        self.questions = []
        self.user_answers = {}
        self.stemmer = PorterStemmer()
        self.stop_words = set(stopwords.words('english'))
        
    def preprocess_text(self, text: str) -> str:
        """
        Clean and preprocess text
        """
        text = re.sub(r'[^a-zA-Z\s]', '', text.lower())
        words = word_tokenize(text)
        words = [self.stemmer.stem(word) for word in words if word not in self.stop_words]
        return ' '.join(words)
    
    def extract_key_topics(self, num_topics: int = 5) -> List[str]:
        """
        Extract key topics using TF-IDF
        """
        if not self.slides_text:
            return []
            
        preprocessed_slides = [self.preprocess_text(slide) for slide in self.slides_text]
        
        try:
            vectorizer = TfidfVectorizer(max_features=num_topics * 3, ngram_range=(1, 2))
            tfidf_matrix = vectorizer.fit_transform(preprocessed_slides)
            
            feature_names = vectorizer.get_feature_names_out()
            importance_scores = np.asarray(tfidf_matrix.sum(axis=0)).ravel()
            
            top_indices = importance_scores.argsort()[-num_topics:][::-1]
            topics = [feature_names[i] for i in top_indices]
            
            return topics
        except Exception:
            return []
    
    def generate_mcq_question(self, sentence: str) -> Dict[str, Any]:
        """
        Generate MCQ by identifying key entities/concepts
        """
        words = word_tokenize(sentence)
        words_filtered = [w for w in words if w.lower() not in self.stop_words and len(w) > 3]
        
        if len(words_filtered) < 2:
            return None
            
        answer = random.choice(words_filtered)
        question_text = sentence.replace(answer, "______")
        
        all_words = []
        for sent in self.sentences:
            all_words.extend([w for w in word_tokenize(sent) 
                            if w.lower() not in self.stop_words and len(w) > 3])
        
        all_words = list(set(all_words))
        if answer in all_words:
            all_words.remove(answer)
        
        if len(all_words) < 3:
            distractors = [f"Option {i}" for i in range(1, 4)]
        else:
            distractors = random.sample(all_words, min(3, len(all_words)))
        
        options = distractors + [answer]
        random.shuffle(options)
        
        return {
            'question': question_text,
            'options': options,
            'correct_answer': answer,
            'type': 'mcq'
        }
    
    def generate_true_false_question(self, sentence: str) -> Dict[str, Any]:
        """
        Generate True/False question
        """
        if random.random() < 0.5:
            return {
                'question': sentence,
                'options': ['True', 'False'],
                'correct_answer': 'True',
                'type': 'true_false'
            }
        else:
            words = word_tokenize(sentence)
            if len(words) > 5:
                idx = random.randint(2, len(words) - 3)
                words[idx] = random.choice(['not', 'never', 'always', 'sometimes'])
                modified_sentence = ' '.join(words)
                
                return {
                    'question': modified_sentence,
                    'options': ['True', 'False'],
                    'correct_answer': 'False',
                    'type': 'true_false'
                }
        
        return None
    
    def generate_quiz(self, num_questions: int = 10, question_type: str = 'mixed') -> List[Dict[str, Any]]:
        """
        Generate a quiz with specified question type
        
        Args:
            num_questions: Number of questions to generate
            question_type: Type of questions - 'mcq', 'true_false', or 'mixed'
        """
        self.questions = []
        
        if not self.sentences:
            return []
        
        valid_sentences = [s for s in self.sentences if len(s.split()) > 8]
        
        if len(valid_sentences) < num_questions:
            valid_sentences = valid_sentences * ((num_questions // len(valid_sentences)) + 1)
        
        selected_sentences = random.sample(valid_sentences, min(num_questions, len(valid_sentences)))
        
        for i, sentence in enumerate(selected_sentences):
            if question_type == 'mcq':
                question = self.generate_mcq_question(sentence)
            elif question_type == 'true_false':
                question = self.generate_true_false_question(sentence)
            else:  # mixed
                if i % 3 == 0:
                    question = self.generate_true_false_question(sentence)
                else:
                    question = self.generate_mcq_question(sentence)
            
            if question:
                self.questions.append(question)
        
        return self.questions
    
    def calculate_score(self, user_answers: Dict[int, str]) -> Tuple[int, int]:
        """
        Calculate quiz score
        """
        correct = 0
        total = len(self.questions)
        
        for idx, answer in user_answers.items():
            if idx < len(self.questions):
                if answer == self.questions[idx]['correct_answer']:
                    correct += 1
        
        return correct, total

# Streamlit App
def main():
    st.set_page_config(
        page_title="🧠 SmartQuiz AI Generator",
        page_icon="🧠",
        layout="wide"
    )
    
    st.title("🧠 SmartQuiz AI Generator")
    st.markdown("### Generate intelligent quizzes from your study materials!")
    
    # Initialize session state
    if 'quiz_generated' not in st.session_state:
        st.session_state.quiz_generated = False
    if 'quiz_ai' not in st.session_state:
        st.session_state.quiz_ai = None
    if 'user_answers' not in st.session_state:
        st.session_state.user_answers = {}
    if 'quiz_submitted' not in st.session_state:
        st.session_state.quiz_submitted = False
    
    # Sidebar
    st.sidebar.header("📚 Input Options")
    input_method = st.sidebar.radio(
        "Choose input method:",
        ["Upload File", "Enter Text"]
    )
    
    if input_method == "Upload File":
        st.sidebar.markdown("**Supported formats:** PPTX, PDF, DOCX, TXT")
        uploaded_file = st.sidebar.file_uploader(
            "Upload your study material",
            type=['pptx', 'pdf', 'docx', 'txt']
        )
        
        if uploaded_file:
            with st.spinner("📖 Processing your file..."):
                # Save uploaded file temporarily
                with tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(uploaded_file.name)[1]) as tmp_file:
                    tmp_file.write(uploaded_file.getvalue())
                    tmp_file_path = tmp_file.name
                
                try:
                    extractor = MultiFormatTextExtractor()
                    file_ext = uploaded_file.name.split('.')[-1].lower()
                    
                    if file_ext == 'pptx':
                        slides_text = extractor.extract_from_pptx(tmp_file_path)
                    elif file_ext == 'pdf':
                        slides_text = extractor.extract_from_pdf(tmp_file_path)
                    elif file_ext == 'docx':
                        slides_text = extractor.extract_from_docx(tmp_file_path)
                    else:  # txt
                        slides_text = extractor.extract_from_txt(tmp_file_path)
                    
                    os.unlink(tmp_file_path)
                    
                    if slides_text:
                        st.sidebar.success(f"✅ Extracted {len(slides_text)} sections from {uploaded_file.name}")
                        
                        num_questions = st.sidebar.slider("Number of questions:", 5, 20, 10)
                        
                        question_type = st.sidebar.selectbox(
                            "Question Type:",
                            ["Mixed (MCQ + True/False)", "Multiple Choice Only", "True/False Only"],
                            help="Choose the type of questions you want in your quiz"
                        )
                        
                        # Map display names to internal values
                        type_mapping = {
                            "Mixed (MCQ + True/False)": "mixed",
                            "Multiple Choice Only": "mcq",
                            "True/False Only": "true_false"
                        }
                        selected_type = type_mapping[question_type]
                        
                        if st.sidebar.button("🎯 Generate Quiz", type="primary"):
                            with st.spinner("🤖 AI is generating your quiz..."):
                                st.session_state.quiz_ai = SmartQuizAI(slides_text)
                                
                                # Extract topics
                                topics = st.session_state.quiz_ai.extract_key_topics()
                                if topics:
                                    st.sidebar.markdown("**🔑 Key Topics Detected:**")
                                    for topic in topics:
                                        st.sidebar.markdown(f"- {topic}")
                                
                                # Generate quiz
                                questions = st.session_state.quiz_ai.generate_quiz(num_questions, selected_type)
                                st.session_state.quiz_generated = True
                                st.session_state.quiz_submitted = False
                                st.session_state.user_answers = {}
                                st.success(f"✨ Generated {len(questions)} {question_type} questions!")
                    else:
                        st.error("❌ Could not extract text from the file.")
                
                except Exception as e:
                    st.error(f"❌ Error: {str(e)}")
                    if os.path.exists(tmp_file_path):
                        os.unlink(tmp_file_path)
    
    else:  # Enter Text
        user_text = st.sidebar.text_area(
            "Enter your study material:",
            height=200,
            placeholder="Paste your notes, articles, or study material here..."
        )
        
        if user_text:
            num_questions = st.sidebar.slider("Number of questions:", 5, 20, 10)
            
            question_type = st.sidebar.selectbox(
                "Question Type:",
                ["Mixed (MCQ + True/False)", "Multiple Choice Only", "True/False Only"],
                help="Choose the type of questions you want in your quiz"
            )
            
            # Map display names to internal values
            type_mapping = {
                "Mixed (MCQ + True/False)": "mixed",
                "Multiple Choice Only": "mcq",
                "True/False Only": "true_false"
            }
            selected_type = type_mapping[question_type]
            
            if st.sidebar.button("🎯 Generate Quiz", type="primary"):
                with st.spinner("🤖 AI is generating your quiz..."):
                    # Split text into paragraphs
                    slides_text = [p.strip() for p in user_text.split('\n\n') if p.strip()]
                    if not slides_text:
                        slides_text = [user_text]
                    
                    st.session_state.quiz_ai = SmartQuizAI(slides_text)
                    
                    # Extract topics
                    topics = st.session_state.quiz_ai.extract_key_topics()
                    if topics:
                        st.sidebar.markdown("**🔑 Key Topics Detected:**")
                        for topic in topics:
                            st.sidebar.markdown(f"- {topic}")
                    
                    # Generate quiz
                    questions = st.session_state.quiz_ai.generate_quiz(num_questions, selected_type)
                    st.session_state.quiz_generated = True
                    st.session_state.quiz_submitted = False
                    st.session_state.user_answers = {}
                    st.success(f"✨ Generated {len(questions)} {question_type} questions!")
    
    # Main content area
    if st.session_state.quiz_generated and st.session_state.quiz_ai:
        st.markdown("---")
        st.header("📝 Your Quiz")
        
        # Display questions
        questions = st.session_state.quiz_ai.questions
        
        if not st.session_state.quiz_submitted:
            with st.form("quiz_form"):
                for idx, q in enumerate(questions):
                    st.markdown(f"**Question {idx + 1}:** {q['question']}")
                    
                    answer = st.radio(
                        f"Select your answer:",
                        options=q['options'],
                        key=f"q_{idx}",
                        index=None,
                        label_visibility="collapsed"
                    )
                    
                    if answer is not None:
                        st.session_state.user_answers[idx] = answer
                    st.markdown("---")
                
                submit_button = st.form_submit_button("✅ Submit Quiz", type="primary")
                
                if submit_button:
                    # Check if all questions are answered
                    unanswered = len(questions) - len(st.session_state.user_answers)
                    if unanswered > 0:
                        st.error(f"⚠️ Please answer all questions! {unanswered} question(s) remaining.")
                    else:
                        st.session_state.quiz_submitted = True
                        st.rerun()
        
        else:
            # Show results
            correct, total = st.session_state.quiz_ai.calculate_score(st.session_state.user_answers)
            percentage = (correct / total) * 100
            
            st.success(f"## 🎉 Quiz Completed!")
            st.metric("Your Score", f"{correct}/{total}", f"{percentage:.1f}%")
            
            # Progress bar
            st.progress(correct / total)
            
            # Show detailed results
            st.markdown("### 📊 Detailed Results")
            
            for idx, q in enumerate(questions):
                user_answer = st.session_state.user_answers.get(idx, "No answer")
                correct_answer = q['correct_answer']
                is_correct = user_answer == correct_answer
                
                if is_correct:
                    st.success(f"**Q{idx + 1}:** {q['question']}")
                    st.markdown(f"✅ Your answer: **{user_answer}** (Correct!)")
                else:
                    st.error(f"**Q{idx + 1}:** {q['question']}")
                    st.markdown(f"❌ Your answer: **{user_answer}**")
                    st.markdown(f"✅ Correct answer: **{correct_answer}**")
                
                st.markdown("---")
            
            # Retry button
            if st.button("🔄 Generate New Quiz"):
                st.session_state.quiz_generated = False
                st.session_state.quiz_submitted = False
                st.session_state.user_answers = {}
                st.rerun()
    
    else:
        # Welcome screen
        st.markdown("""
        ## 👋 Welcome to SmartQuiz AI!
        
        This intelligent quiz generator uses advanced AI to create customized quizzes from your study materials.
        
        ### 🚀 How to use:
        1. **Choose your input method** in the sidebar
        2. **Upload a file** (PPTX, PDF, DOCX, TXT) or **paste text**
        3. **Select number of questions**
        4. **Click "Generate Quiz"**
        5. **Take the quiz** and get instant feedback!
        
        ### ✨ Features:
        - 📄 Multiple file format support
        - 🤖 AI-powered question generation
        - 🎯 Multiple choice and True/False questions
        - 🔑 Automatic key topic extraction
        - 📊 Instant scoring and feedback
        
        **Get started by selecting an input method in the sidebar!** 👈
        """)

if __name__ == "__main__":
    main()
