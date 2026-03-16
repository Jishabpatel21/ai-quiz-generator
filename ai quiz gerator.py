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
import matplotlib.pyplot as plt
import seaborn as sns
from pptx import Presentation
import PyPDF2
from docx import Document
import warnings
warnings.filterwarnings('ignore')

# Download required NLTK data
try:
    nltk.data.find('tokenizers/punkt')
except LookupError:
    nltk.download('punkt')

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
                if slide_text:  # Only add slides with content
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
                        # Split text by potential slide separators
                        lines = text.split('\n')
                        current_slide = []
                        
                        for line in lines:
                            line = line.strip()
                            if line:
                                # Simple heuristic: new slide on page breaks or major headings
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
            current_slide = []
            
            for paragraph in doc.paragraphs:
                text = paragraph.text.strip()
                if text:
                    # Heuristic: new slide on heading styles or page breaks
                    is_heading = paragraph.style.name.startswith('Heading')
                    
                    if is_heading and current_slide:
                        slides_text.append(" ".join(current_slide))
                        current_slide = []
                    
                    current_slide.append(text)
            
            # Add the last slide
            if current_slide:
                slides_text.append(" ".join(current_slide))
            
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
            
            # Split by double newlines (common slide separator)
            slides = content.split('\n\n')
            return [slide.strip() for slide in slides if slide.strip()]
        except Exception as e:
            raise Exception(f"Error reading TXT file: {e}")

class SmartQuizAI:
    def __init__(self):
        self.presentation_text = ""
        self.slides_content = []
        self.topics = []
        self.questions = []
        self.user_responses = []
        self.performance_data = {}
        self.stemmer = PorterStemmer()
        self.stop_words = set(stopwords.words('english'))
        self.text_extractor = MultiFormatTextExtractor()
        self.supported_formats = {
            '.pptx': 'PowerPoint Presentation',
            '.ppt': 'PowerPoint Presentation',
            '.pdf': 'PDF Document',
            '.docx': 'Word Document',
            '.doc': 'Word Document',
            '.txt': 'Text File'
        }
        
    def get_supported_formats(self) -> Dict[str, str]:
        """Return supported file formats"""
        return self.supported_formats
    
    def extract_text_from_file(self, file_path: str) -> List[str]:
        """
        Extract text from any supported file format
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"File not found: {file_path}")
        
        file_extension = os.path.splitext(file_path)[1].lower()
        
        if file_extension not in self.supported_formats:
            raise ValueError(f"Unsupported file format: {file_extension}. "
                           f"Supported formats: {', '.join(self.supported_formats.keys())}")
        
        # Clear previous content
        self.slides_content = []
        self.presentation_text = ""
        
        # Extract based on file type
        if file_extension in ['.pptx', '.ppt']:
            self.slides_content = self.text_extractor.extract_from_pptx(file_path)
        elif file_extension == '.pdf':
            self.slides_content = self.text_extractor.extract_from_pdf(file_path)
        elif file_extension in ['.docx', '.doc']:
            self.slides_content = self.text_extractor.extract_from_docx(file_path)
        elif file_extension == '.txt':
            self.slides_content = self.text_extractor.extract_from_txt(file_path)
        
        self.presentation_text = " ".join(self.slides_content)
        
        if not self.slides_content:
            raise ValueError("No content could be extracted from the file.")
        
        print(f"Successfully extracted {len(self.slides_content)} 'slides/pages' from {file_path}")
        return self.slides_content
    
    def preprocess_text(self, text: str) -> str:
        """
        Clean and preprocess text for NLP processing
        """
        # Remove special characters and digits, but keep basic punctuation
        text = re.sub(r'[^\w\s\.\,\?\!]', '', text)
        # Convert to lowercase
        text = text.lower()
        # Tokenize and remove stopwords
        words = word_tokenize(text)
        words = [self.stemmer.stem(word) for word in words if word not in self.stop_words and len(word) > 2]
        return ' '.join(words)
    
    def extract_topics(self, num_topics: int = 5) -> List[str]:
        """
        Extract main topics from content using TF-IDF
        """
        if not self.slides_content:
            return []
        
        # Preprocess slides
        processed_slides = [self.preprocess_text(slide) for slide in self.slides_content]
        
        # Use TF-IDF to find important terms
        vectorizer = TfidfVectorizer(max_features=100, ngram_range=(1, 3), stop_words='english')
        tfidf_matrix = vectorizer.fit_transform(processed_slides)
        
        # Get feature names and their importance scores
        feature_names = vectorizer.get_feature_names_out()
        tfidf_scores = np.array(tfidf_matrix.sum(axis=0)).flatten()
        
        # Sort terms by importance
        important_terms = sorted(zip(feature_names, tfidf_scores), 
                               key=lambda x: x[1], reverse=True)[:num_topics*2]
        
        # Filter out very short terms and select final topics
        final_topics = []
        for term, score in important_terms:
            if len(term) > 3 and not term.isdigit():
                final_topics.append(term)
            if len(final_topics) >= num_topics:
                break
        
        self.topics = final_topics
        return self.topics
    
    def generate_mcq_question(self, sentence: str, topic: str) -> Dict:
        """
        Generate multiple choice question from a sentence
        """
        # Clean the sentence
        clean_sentence = re.sub(r'[^\w\s\.\,\?\!]', '', sentence)
        words = word_tokenize(clean_sentence)
        
        # Find suitable words to replace (nouns, adjectives)
        pos_tags = nltk.pos_tag(words)
        
        candidates = []
        for word, pos in pos_tags:
            if pos.startswith('NN') or pos.startswith('JJ') or pos.startswith('VB'):  # Nouns, adjectives, verbs
                if len(word) > 3 and word.lower() not in self.stop_words:
                    candidates.append((word, pos))
        
        if not candidates:
            return None
        
        # Choose a word to replace
        target_word, target_pos = random.choice(candidates)
        
        # Generate distractors
        distractors = self._generate_distractors(target_word, target_pos)
        
        question_text = clean_sentence.replace(target_word, "______")
        
        # Create question dictionary
        question = {
            'type': 'mcq',
            'question': f"Complete the sentence: {question_text}",
            'options': distractors + [target_word],
            'correct_answer': target_word,
            'topic': topic,
            'difficulty': 'medium'
        }
        
        # Shuffle options
        random.shuffle(question['options'])
        return question
    
    def generate_true_false_question(self, sentence: str, topic: str) -> Dict:
        """
        Generate true/false question from a sentence
        """
        clean_sentence = re.sub(r'[^\w\s\.\,\?\!]', '', sentence)
        
        # Sometimes modify the sentence to make it false (30% chance)
        if random.random() > 0.7:
            words = word_tokenize(clean_sentence)
            if len(words) > 4:
                # Insert a negative or change a key word
                modification_techniques = [
                    lambda w: w[:-2] + ["not"] + w[-2:],  # Add "not"
                    lambda w: w[:-1] + ["incorrect"] if random.random() > 0.5 else w[:-1] + ["wrong"],  # Change last word
                    lambda w: w[:2] + ["never"] + w[2:] if len(w) > 4 else w  # Add "never"
                ]
                modified_words = random.choice(modification_techniques)(words)
                modified_sentence = " ".join(modified_words)
                is_correct = False
            else:
                modified_sentence = clean_sentence
                is_correct = True
        else:
            modified_sentence = clean_sentence
            is_correct = True
        
        question = {
            'type': 'true_false',
            'question': f"Is this statement true? \"{modified_sentence}\"",
            'options': ['True', 'False'],
            'correct_answer': 'True' if is_correct else 'False',
            'topic': topic,
            'difficulty': 'easy'
        }
        return question
    
    def generate_short_answer_question(self, sentence: str, topic: str) -> Dict:
        """
        Generate short answer question
        """
        clean_sentence = re.sub(r'[^\w\s\.\,\?\!]', '', sentence)
        
        # Create different types of short answer questions
        question_types = [
            f"Explain: {clean_sentence}",
            f"What is the main idea of: {clean_sentence}",
            f"Describe the concept mentioned: {clean_sentence}",
            f"Provide more details about: {clean_sentence}"
        ]
        
        question_text = random.choice(question_types)
        
        question = {
            'type': 'short_answer',
            'question': question_text,
            'correct_answer': clean_sentence,  # Base answer
            'topic': topic,
            'difficulty': 'hard'
        }
        return question
    
    def generate_fill_blank_question(self, sentence: str, topic: str) -> Dict:
        """
        Generate fill-in-the-blank question
        """
        clean_sentence = re.sub(r'[^\w\s\.\,\?\!]', '', sentence)
        words = word_tokenize(clean_sentence)
        
        if len(words) < 5:
            return None
        
        # Remove a random word (not first or last, and not stopwords)
        eligible_indices = [i for i in range(1, len(words)-1) 
                          if words[i].lower() not in self.stop_words and len(words[i]) > 3]
        
        if not eligible_indices:
            return None
        
        blank_index = random.choice(eligible_indices)
        correct_answer = words[blank_index]
        words[blank_index] = "______"
        
        question_text = " ".join(words)
        
        question = {
            'type': 'fill_blank',
            'question': f"Fill in the blank: {question_text}",
            'correct_answer': correct_answer,
            'topic': topic,
            'difficulty': 'medium'
        }
        return question
    
    def _generate_distractors(self, target_word: str, pos: str) -> List[str]:
        """
        Generate distractors for MCQ questions using semantic similarity and common confusions
        """
        # Enhanced distractor database
        distractor_database = {
            'network': ['system', 'connection', 'web', 'link', 'grid'],
            'computer': ['machine', 'device', 'system', 'processor', 'calculator'],
            'data': ['information', 'facts', 'numbers', 'statistics', 'details'],
            'protocol': ['standard', 'procedure', 'method', 'system', 'convention'],
            'security': ['safety', 'protection', 'defense', 'privacy', 'safeguard'],
            'system': ['network', 'framework', 'structure', 'organization', 'setup'],
            'software': ['program', 'application', 'code', 'package', 'tool'],
            'hardware': ['equipment', 'device', 'component', 'machine', 'tool'],
            'algorithm': ['procedure', 'method', 'process', 'technique', 'formula'],
            'database': ['repository', 'storage', 'archive', 'collection', 'bank'],
            'server': ['computer', 'host', 'node', 'machine', 'center'],
            'client': ['user', 'customer', 'workstation', 'terminal', 'endpoint'],
            'internet': ['web', 'net', 'cyberspace', 'online', 'network'],
            'cloud': ['internet', 'online', 'remote', 'virtual', 'distributed'],
            'mobile': ['portable', 'wireless', 'cellular', 'handheld', 'smart']
        }
        
        # Check if we have predefined distractors for this word
        base_word = target_word.lower()
        for key, distractors in distractor_database.items():
            if key in base_word or base_word in key:
                return random.sample(distractors, 3)
        
        # Generate based on word type
        if pos.startswith('NN'):  # Nouns
            generic_distractors = ['system', 'process', 'method', 'technique', 'approach', 'concept', 'element']
        elif pos.startswith('JJ'):  # Adjectives
            generic_distractors = ['different', 'various', 'multiple', 'several', 'diverse', 'alternative']
        elif pos.startswith('VB'):  # Verbs
            generic_distractors = ['create', 'develop', 'build', 'make', 'generate', 'produce']
        else:
            generic_distractors = ['important', 'basic', 'fundamental', 'primary', 'main', 'key']
        
        return random.sample(generic_distractors, 3)
    
    def generate_quiz(self, num_questions: int = 10, question_types: List[str] = None) -> List[Dict]:
        """
        Generate quiz questions from content
        """
        if not self.slides_content:
            raise ValueError("No content loaded. Please extract text from a file first.")
        
        # Default question types
        if question_types is None:
            question_types = ['mcq', 'true_false', 'short_answer', 'fill_blank']
        
        # Extract topics if not already done
        if not self.topics:
            self.extract_topics()
        
        questions = []
        sentences = []
        
        # Extract sentences from slides/pages
        for slide in self.slides_content:
            slide_sentences = sent_tokenize(slide)
            for sentence in slide_sentences:
                if len(sentence.split()) > 4:  # Minimum 5 words
                    sentences.append((sentence, random.choice(self.topics)))
        
        if not sentences:
            raise ValueError("No suitable sentences found for question generation.")
        
        # Question generation functions mapping
        question_generators = {
            'mcq': self.generate_mcq_question,
            'true_false': self.generate_true_false_question,
            'short_answer': self.generate_short_answer_question,
            'fill_blank': self.generate_fill_blank_question
        }
        
        # Generate questions
        for i in range(min(num_questions, len(sentences))):
            sentence, topic = sentences[i]
            
            # Try different question types until one works
            for q_type in random.sample(question_types, len(question_types)):
                if q_type in question_generators:
                    question = question_generators[q_type](sentence, topic)
                    if question:
                        question['id'] = i + 1
                        questions.append(question)
                        break
        
        self.questions = questions[:num_questions]
        return self.questions
    
    def take_quiz(self):
        """
        Interactive quiz taking interface
        """
        if not self.questions:
            print("No questions generated. Please generate quiz first.")
            return
        
        print("=" * 60)
        print("Welcome to SmartQuiz AI!")
        print("=" * 60)
        
        self.user_responses = []
        
        for i, question in enumerate(self.questions, 1):
            print(f"\nQuestion {i}/{len(self.questions)}:")
            print(f"Topic: {question['topic']}")
            print(f"Type: {question['type'].replace('_', ' ').title()}")
            print(f"Question: {question['question']}")
            
            if question['type'] in ['mcq', 'true_false']:
                for j, option in enumerate(question['options'], 1):
                    print(f"  {j}. {option}")
                
                while True:
                    try:
                        if question['type'] == 'mcq':
                            answer = input("Enter your choice (1-4): ")
                            user_answer = question['options'][int(answer) - 1]
                        else:  # true_false
                            answer = input("Enter your choice (1-True, 2-False): ")
                            user_answer = question['options'][int(answer) - 1]
                        break
                    except (ValueError, IndexError):
                        print("Invalid input. Please enter a valid number.")
            
            elif question['type'] == 'fill_blank':
                user_answer = input("Enter the missing word: ")
            
            else:  # short_answer
                user_answer = input("Enter your answer: ")
            
            self.user_responses.append({
                'question_id': question['id'],
                'user_answer': user_answer,
                'correct_answer': question['correct_answer'],
                'topic': question['topic'],
                'type': question['type']
            })
    
    def evaluate_performance(self) -> Dict:
        """
        Evaluate user performance and generate analysis
        """
        if not self.user_responses:
            print("No responses to evaluate.")
            return {}
        
        total_questions = len(self.user_responses)
        correct_answers = 0
        topic_performance = defaultdict(lambda: {'total': 0, 'correct': 0})
        type_performance = defaultdict(lambda: {'total': 0, 'correct': 0})
        
        for response in self.user_responses:
            topic = response['topic']
            question_type = response['type']
            user_answer = response['user_answer'].strip().lower()
            correct_answer = response['correct_answer'].strip().lower()
            
            # Update topic performance
            topic_performance[topic]['total'] += 1
            type_performance[question_type]['total'] += 1
            
            # Check if answer is correct
            is_correct = False
            
            if question_type in ['mcq', 'true_false', 'fill_blank']:
                is_correct = user_answer == correct_answer
            else:  # short_answer
                similarity = self._calculate_similarity(user_answer, correct_answer)
                is_correct = similarity > 0.5  # Lower threshold for short answers
            
            if is_correct:
                correct_answers += 1
                topic_performance[topic]['correct'] += 1
                type_performance[question_type]['correct'] += 1
        
        # Calculate percentages
        overall_score = (correct_answers / total_questions) * 100
        
        topic_scores = {}
        for topic, stats in topic_performance.items():
            topic_scores[topic] = (stats['correct'] / stats['total']) * 100
        
        type_scores = {}
        for q_type, stats in type_performance.items():
            type_scores[q_type] = (stats['correct'] / stats['total']) * 100
        
        # Identify strong and weak areas
        strong_topics = [topic for topic, score in topic_scores.items() if score >= 70]
        weak_topics = [topic for topic, score in topic_scores.items() if score < 50]
        
        self.performance_data = {
            'overall_score': overall_score,
            'total_questions': total_questions,
            'correct_answers': correct_answers,
            'topic_scores': dict(topic_scores),
            'type_scores': dict(type_scores),
            'strong_areas': strong_topics,
            'weak_areas': weak_topics,
            'responses': self.user_responses
        }
        
        return self.performance_data
    
    def _calculate_similarity(self, text1: str, text2: str) -> float:
        """
        Calculate similarity between two texts using cosine similarity
        """
        # Preprocess texts
        processed1 = self.preprocess_text(text1)
        processed2 = self.preprocess_text(text2)
        
        if not processed1 or not processed2:
            return 0.0
        
        # Create TF-IDF vectors
        vectorizer = TfidfVectorizer()
        try:
            tfidf_matrix = vectorizer.fit_transform([processed1, processed2])
            similarity = cosine_similarity(tfidf_matrix[0:1], tfidf_matrix[1:2])[0][0]
            return similarity
        except:
            # Fallback to Jaccard similarity
            words1 = set(processed1.split())
            words2 = set(processed2.split())
            
            if not words1 or not words2:
                return 0.0
            
            intersection = len(words1.intersection(words2))
            union = len(words1.union(words2))
            
            return intersection / union if union > 0 else 0.0
    
    def generate_report(self):
        """
        Generate performance analysis report
        """
        if not self.performance_data:
            print("No performance data available. Please evaluate performance first.")
            return
        
        print("\n" + "=" * 60)
        print("SMARTQUIZ AI - PERFORMANCE REPORT")
        print("=" * 60)
        
        data = self.performance_data
        
        print(f"\nOverall Score: {data['overall_score']:.1f}%")
        print(f"Correct Answers: {data['correct_answers']}/{data['total_questions']}")
        
        print(f"\nTopic-wise Performance:")
        for topic, score in sorted(data['topic_scores'].items(), key=lambda x: x[1], reverse=True):
            performance_indicator = "✓" if score >= 70 else "~" if score >= 50 else "✗"
            print(f"  {performance_indicator} {topic}: {score:.1f}%")
        
        print(f"\nQuestion Type Performance:")
        for q_type, score in data['type_scores'].items():
            type_name = q_type.replace('_', ' ').title()
            print(f"  {type_name}: {score:.1f}%")
        
        print(f"\nStrong Areas: {', '.join(data['strong_areas']) if data['strong_areas'] else 'None'}")
        print(f"Weak Areas: {', '.join(data['weak_areas']) if data['weak_areas'] else 'None'}")
        
        # Generate visualization
        self._create_visualization()
    
    def _create_visualization(self):
        """
        Create visualization of performance data
        """
        if not self.performance_data:
            return
        
        data = self.performance_data
        
        # Create subplots
        fig, ((ax1, ax2), (ax3, ax4)) = plt.subplots(2, 2, figsize=(16, 12))
        
        # Overall score gauge
        self._create_score_gauge(ax1, data['overall_score'])
        
        # Topic performance bar chart
        topics = list(data['topic_scores'].keys())
        scores = list(data['topic_scores'].values())
        
        colors = ['green' if score >= 70 else 'orange' if score >= 50 else 'red' 
                 for score in scores]
        
        bars = ax2.bar(range(len(topics)), scores, color=colors, alpha=0.7)
        ax2.set_title('Topic-wise Performance', fontsize=14, fontweight='bold')
        ax2.set_ylabel('Score (%)')
        ax2.set_ylim(0, 100)
        ax2.set_xticks(range(len(topics)))
        ax2.set_xticklabels(topics, rotation=45, ha='right')
        
        # Add value labels on bars
        for bar, score in zip(bars, scores):
            height = bar.get_height()
            ax2.text(bar.get_x() + bar.get_width()/2., height + 1,
                    f'{score:.1f}%', ha='center', va='bottom')
        
        # Question type performance pie chart
        types = [t.replace('_', ' ').title() for t in data['type_scores'].keys()]
        type_scores = list(data['type_scores'].values())
        
        ax3.pie(type_scores, labels=types, autopct='%1.1f%%', startangle=90,
                colors=['#ff9999','#66b3ff','#99ff99','#ffcc99'])
        ax3.set_title('Performance by Question Type', fontsize=14, fontweight='bold')
        
        # Strong/Weak areas
        ax4.axis('off')
        strong_text = "Strong Areas:\n" + "\n".join([f"• {area}" for area in data['strong_areas']]) if data['strong_areas'] else "Strong Areas: None"
        weak_text = "\n\nWeak Areas:\n" + "\n".join([f"• {area}" for area in data['weak_areas']]) if data['weak_areas'] else "\n\nWeak Areas: None"
        
        ax4.text(0.1, 0.9, strong_text, transform=ax4.transAxes, fontsize=12,
                verticalalignment='top', color='green', fontweight='bold')
        ax4.text(0.1, 0.5, weak_text, transform=ax4.transAxes, fontsize=12,
                verticalalignment='top', color='red', fontweight='bold')
        
        plt.tight_layout()
        plt.savefig('quiz_performance_detailed.png', dpi=300, bbox_inches='tight')
        plt.show()
    
    def _create_score_gauge(self, ax, score):
        """Create a gauge chart for overall score"""
        # Parameters for the gauge
        angles = np.linspace(0, 180, 100)
        colors = np.array(['red'] * 33 + ['orange'] * 34 + ['green'] * 33)
        
        # Plot the gauge
        for i, (angle, color) in enumerate(zip(angles, colors)):
            ax.plot([0, np.cos(np.radians(angle))], [0, np.sin(np.radians(angle))], 
                   color=color, linewidth=10)
        
        # Add needle
        needle_angle = 180 * (score / 100)
        ax.plot([0, 0.9 * np.cos(np.radians(needle_angle))], 
               [0, 0.9 * np.sin(np.radians(needle_angle))], 
               color='black', linewidth=4)
        
        # Add score text
        ax.text(0, -0.2, f'{score:.1f}%', ha='center', va='center', 
               fontsize=20, fontweight='bold')
        ax.text(0, -0.35, 'Overall Score', ha='center', va='center', 
               fontsize=12)
        
        ax.set_xlim(-1, 1)
        ax.set_ylim(-0.4, 1)
        ax.axis('off')
    
    def save_quiz_data(self, filename: str = "quiz_data.txt"):
        """
        Save quiz questions and performance data to file
        """
        with open(filename, 'w', encoding='utf-8') as f:
            f.write("SMARTQUIZ AI - QUIZ DATA\n")
            f.write("=" * 50 + "\n\n")
            
            f.write("QUESTIONS:\n")
            for question in self.questions:
                f.write(f"Q{question['id']}: {question['question']}\n")
                if question['type'] in ['mcq', 'true_false']:
                    for j, option in enumerate(question['options'], 1):
                        f.write(f"  {j}. {option}\n")
                f.write(f"Correct Answer: {question['correct_answer']}\n")
                f.write(f"Topic: {question['topic']}, Type: {question['type']}, Difficulty: {question['difficulty']}\n\n")
            
            if self.performance_data:
                f.write("\nPERFORMANCE ANALYSIS:\n")
                f.write("=" * 50 + "\n")
                f.write(f"Overall Score: {self.performance_data['overall_score']:.1f}%\n")
                f.write(f"Correct Answers: {self.performance_data['correct_answers']}/{self.performance_data['total_questions']}\n")
                f.write(f"Strong Areas: {', '.join(self.performance_data['strong_areas'])}\n")
                f.write(f"Weak Areas: {', '.join(self.performance_data['weak_areas'])}\n")
                
                f.write("\nDetailed Performance:\n")
                for response in self.performance_data['responses']:
                    question = next(q for q in self.questions if q['id'] == response['question_id'])
                    f.write(f"Q{response['question_id']}: {question['question']}\n")
                    f.write(f"Your Answer: {response['user_answer']}\n")
                    f.write(f"Correct Answer: {response['correct_answer']}\n")
                    f.write("---\n")

def main():
    """
    Main function to demonstrate SmartQuiz AI with multiple file formats
    """
    quiz_ai = SmartQuizAI()
    
    print("=" * 70)
    print("SMARTQUIZ AI - Multi-Format Quiz Generation System")
    print("=" * 70)
    
    # Display supported formats
    formats = quiz_ai.get_supported_formats()
    print(f"\nSupported File Formats: {', '.join(formats.keys())}")
    
    # Demo with sample content for different formats
    print("\n1. Testing with sample content...")
    
    # Sample content that mimics different file types
    sample_content = [
        "Computer networks connect devices to share resources and information. Networks can be classified as LAN, WAN, or MAN based on geographical coverage.",
        "The OSI model has seven layers: Physical, Data Link, Network, Transport, Session, Presentation, and Application. Each layer has specific functions in data communication.",
        "TCP IP is the fundamental protocol suite for internet communication. It consists of four layers: Link, Internet, Transport, and Application.",
        "Network security involves protecting data and resources from unauthorized access. Common security measures include firewalls, encryption, and authentication protocols.",
        "Wireless networks use radio waves for communication. WiFi and Bluetooth are common wireless technologies with different ranges and data rates.",
        "Cloud computing delivers computing services over the internet. It provides scalability, flexibility, and cost-effectiveness for businesses.",
        "Artificial Intelligence involves creating intelligent machines that can learn and make decisions. Machine learning is a subset of AI that uses algorithms to learn from data.",
        "Database management systems organize and store data efficiently. SQL is the standard language for relational database management."
    ]
    
    quiz_ai.slides_content = sample_content
    quiz_ai.presentation_text = " ".join(sample_content)
    
    print("Extracting topics...")
    topics = quiz_ai.extract_topics()
    print(f"Detected topics: {', '.join(topics)}")
    
    print("\nGenerating quiz questions...")
    questions = quiz_ai.generate_quiz(num_questions=8)
    print(f"Generated {len(questions)} questions of various types")
    
    # Display sample questions
    print("\nSample Questions:")
    for i, q in enumerate(questions[:2], 1):
        print(f"{i}. {q['question']}")
        if q['type'] in ['mcq', 'true_false']:
            for j, option in enumerate(q['options'], 1):
                print(f"   {j}. {option}")
        print(f"   Type: {q['type']}, Topic: {q['topic']}\n")
    
    # Interactive demo
    while True:
        print("\nOptions:")
        print("1. Take generated quiz")
        print("2. Load from actual file (PPTX/PDF/DOCX/TXT)")
        print("3. Exit")
        
        choice = input("Enter your choice (1-3): ").strip()
        
        if choice == '1':
            # Take the quiz with sample content
            quiz_ai.take_quiz()
            
            # Evaluate performance
            print("\nEvaluating performance...")
            performance = quiz_ai.evaluate_performance()
            
            # Generate report
            quiz_ai.generate_report()
            
            # Save data
            quiz_ai.save_quiz_data("sample_quiz_results.txt")
            print("\nQuiz data saved to 'sample_quiz_results.txt'")
            
        elif choice == '2':
            # Load from actual file
            file_path = input("Enter the path to your file: ").strip()
            
            try:
                # Extract text from file
                slides = quiz_ai.extract_text_from_file(file_path)
                
                # Generate topics and quiz
                topics = quiz_ai.extract_topics()
                print(f"Detected topics: {', '.join(topics)}")
                
                questions = quiz_ai.generate_quiz(num_questions=10)
                print(f"Generated {len(questions)} questions")
                
                # Take quiz
                quiz_ai.take_quiz()
                
                # Evaluate and report
                performance = quiz_ai.evaluate_performance()
                quiz_ai.generate_report()
                
                # Save results
                base_name = os.path.splitext(os.path.basename(file_path))[0]
                quiz_ai.save_quiz_data(f"{base_name}_quiz_results.txt")
                print(f"\nQuiz data saved to '{base_name}_quiz_results.txt'")
                
            except Exception as e:
                print(f"Error: {e}")
                
        elif choice == '3':
            print("Thank you for using SmartQuiz AI!")
            break
        
        else:
            print("Invalid choice. Please try again.")

if __name__ == "__main__":
    main()