import streamlit as st
import json
import sqlite3
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
import uuid
import re
from typing import Dict, List, Tuple, Optional
import numpy as np
from dataclasses import dataclass
import asyncio
from sentence_transformers import SentenceTransformer
import requests
import time

# Configuration
HUGGING_FACE_API_URL = "https://api-inference.huggingface.co/models/microsoft/DialoGPT-medium"
EMBEDDING_MODEL = "all-MiniLM-L6-v2"

@dataclass
class Question:
    id: str
    text: str
    category: str
    difficulty: str
    ideal_answer: str
    keywords: List[str]
    role_specific: List[str]
    points: int

@dataclass
class InterviewState:
    session_id: str
    phase: str
    question_index: int
    current_question: Optional[Question]
    candidate_profile: Dict
    responses: List[Dict]
    scores: Dict
    start_time: datetime
    
class QuestionBank:
    def __init__(self):
        self.questions = self._initialize_questions()
        
    def _initialize_questions(self) -> List[Question]:
        """Initialize the question bank with diverse Excel questions"""
        questions_data = [
            # Basic Level Questions
            {
                "id": "basic_001",
                "text": "How would you use VLOOKUP to find a customer's information from a customer database?",
                "category": "formulas",
                "difficulty": "basic",
                "ideal_answer": "VLOOKUP searches for a value in the first column of a table and returns a value in the same row from another column. Syntax: =VLOOKUP(lookup_value, table_array, col_index_num, FALSE). Use FALSE for exact match.",
                "keywords": ["vlookup", "lookup", "table", "exact match", "false", "column index"],
                "role_specific": ["finance", "operations", "analytics"],
                "points": 10
            },
            {
                "id": "basic_002", 
                "text": "What's the difference between COUNT and COUNTA functions?",
                "category": "formulas",
                "difficulty": "basic",
                "ideal_answer": "COUNT counts cells containing numerical values only, while COUNTA counts all non-empty cells including text, numbers, and other data types.",
                "keywords": ["count", "counta", "numerical", "non-empty", "cells"],
                "role_specific": ["finance", "operations", "analytics"],
                "points": 8
            },
            {
                "id": "basic_003",
                "text": "How do you create a basic PivotTable in Excel?",
                "category": "data_analysis",
                "difficulty": "basic", 
                "ideal_answer": "Select your data range, go to Insert tab, click PivotTable, choose where to place it, then drag fields to Rows, Columns, Values, and Filters areas in the PivotTable Fields panel.",
                "keywords": ["pivottable", "insert", "fields", "rows", "columns", "values", "filters"],
                "role_specific": ["finance", "operations", "analytics"],
                "points": 12
            },
            
            # Intermediate Level Questions
            {
                "id": "inter_001",
                "text": "Explain INDEX-MATCH and why it might be preferred over VLOOKUP.",
                "category": "formulas",
                "difficulty": "intermediate",
                "ideal_answer": "INDEX-MATCH combines INDEX and MATCH functions for flexible lookups. INDEX returns a value from a specified position, MATCH finds the position. Advantages: works left-to-right and right-to-left, more efficient for large datasets, won't break if columns are inserted.",
                "keywords": ["index", "match", "flexible", "lookup", "position", "efficient", "columns"],
                "role_specific": ["finance", "analytics"],
                "points": 15
            },
            {
                "id": "inter_002",
                "text": "How would you use SUMIFS to calculate total sales for specific criteria?",
                "category": "formulas", 
                "difficulty": "intermediate",
                "ideal_answer": "SUMIFS sums cells based on multiple criteria. Syntax: =SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2, ...). Example: =SUMIFS(C:C, A:A, 'Product A', B:B, '>1000') sums column C where column A equals 'Product A' and column B is greater than 1000.",
                "keywords": ["sumifs", "multiple criteria", "sum_range", "criteria_range", "conditions"],
                "role_specific": ["finance", "operations", "analytics"],
                "points": 15
            },
            {
                "id": "inter_003",
                "text": "What are array formulas and when would you use them?",
                "category": "formulas",
                "difficulty": "intermediate", 
                "ideal_answer": "Array formulas perform calculations on arrays of data simultaneously. Entered with Ctrl+Shift+Enter (legacy) or automatically in Excel 365. Useful for complex calculations across multiple cells, conditional summing, or processing entire ranges at once.",
                "keywords": ["array", "formulas", "ctrl+shift+enter", "excel 365", "ranges", "simultaneous"],
                "role_specific": ["analytics", "finance"],
                "points": 18
            },
            
            # Advanced Level Questions
            {
                "id": "adv_001",
                "text": "Describe how you would build a financial model with scenario analysis using Excel.",
                "category": "financial_modeling",
                "difficulty": "advanced",
                "ideal_answer": "Create base assumptions, build calculation logic, use data tables or scenario manager for multiple scenarios, implement sensitivity analysis with goal seek, use dynamic named ranges, include charts for visualization, and add documentation for assumptions.",
                "keywords": ["financial model", "scenario analysis", "data tables", "sensitivity", "goal seek", "assumptions"],
                "role_specific": ["finance"],
                "points": 25
            },
            {
                "id": "adv_002",
                "text": "How would you automate data processing using Power Query?",
                "category": "automation",
                "difficulty": "advanced",
                "ideal_answer": "Power Query connects to various data sources, transforms data through GUI or M language, handles data cleaning, merging, and shaping. Steps are recorded and can be refreshed automatically. Useful for ETL processes and connecting to databases, web sources, or files.",
                "keywords": ["power query", "data sources", "transform", "m language", "etl", "refresh", "automate"],
                "role_specific": ["analytics", "operations"],
                "points": 22
            },
            {
                "id": "adv_003",
                "text": "Explain how you would optimize Excel performance for large datasets.",
                "category": "optimization",
                "difficulty": "advanced",
                "ideal_answer": "Use efficient formulas (INDEX-MATCH vs VLOOKUP), minimize volatile functions, convert formulas to values when possible, use data models instead of large worksheets, implement proper data types, avoid excessive formatting, and consider Power Pivot for very large datasets.",
                "keywords": ["optimize", "performance", "large datasets", "volatile functions", "data models", "power pivot"],
                "role_specific": ["analytics", "operations"],
                "points": 20
            },
            
            # Situational Questions
            {
                "id": "sit_001", 
                "text": "A colleague asks you to create a dashboard that updates automatically when new sales data is added. How would you approach this?",
                "category": "practical",
                "difficulty": "intermediate",
                "ideal_answer": "I'd use Excel Tables for dynamic ranges, create PivotTables that auto-refresh, use structured references, implement dynamic charts, consider Power Query for data connections, and add slicers for interactivity. Document refresh procedures for users.",
                "keywords": ["dashboard", "automatic", "excel tables", "pivottables", "refresh", "slicers", "dynamic"],
                "role_specific": ["analytics", "operations"],
                "points": 20
            }
        ]
        
        return [Question(**q) for q in questions_data]
    
    def get_questions_by_difficulty(self, difficulty: str) -> List[Question]:
        return [q for q in self.questions if q.difficulty == difficulty]
    
    def get_questions_by_category(self, category: str) -> List[Question]:
        return [q for q in self.questions if q.category == category]
    
    def get_questions_by_role(self, role: str) -> List[Question]:
        return [q for q in self.questions if role in q.role_specific]

class ExcelInterviewer:
    def __init__(self):
        self.question_bank = QuestionBank()
        self.embedding_model = None
        self._initialize_embedding_model()
        
    def _initialize_embedding_model(self):
        """Initialize sentence transformer model for semantic similarity"""
        try:
            self.embedding_model = SentenceTransformer(EMBEDDING_MODEL)
        except Exception as e:
            st.error(f"Error loading embedding model: {e}")
            self.embedding_model = None
    
    def generate_response(self, user_input: str, context: str = "") -> str:
        """Generate AI response using Hugging Face API"""
        try:
            headers = {"Authorization": f"Bearer {st.secrets.get('HUGGINGFACE_API_KEY', '')}"}
            payload = {
                "inputs": {
                    "past_user_inputs": [context] if context else [],
                    "generated_responses": [],
                    "text": user_input
                },
                "parameters": {
                    "max_length": 200,
                    "temperature": 0.7,
                    "do_sample": True
                }
            }
            
            response = requests.post(HUGGING_FACE_API_URL, headers=headers, json=payload)
            
            if response.status_code == 200:
                result = response.json()
                return result.get("generated_text", "I apologize, but I'm having trouble generating a response right now.")
            else:
                return "I'm experiencing technical difficulties. Let me continue with the next question."
                
        except Exception as e:
            return f"I'm having some technical issues, but let's continue with our interview."
    
    def evaluate_answer(self, question: Question, user_answer: str) -> Dict:
        """Evaluate user answer using multiple scoring methods"""
        score_breakdown = {
            "semantic_similarity": 0,
            "keyword_match": 0,
            "total_score": 0,
            "feedback": ""
        }
        
        # Keyword matching score
        keyword_score = self._calculate_keyword_score(question, user_answer)
        score_breakdown["keyword_match"] = keyword_score
        
        # Semantic similarity score (if model available)
        semantic_score = 0
        if self.embedding_model:
            semantic_score = self._calculate_semantic_similarity(question, user_answer)
        score_breakdown["semantic_similarity"] = semantic_score
        
        # Combined score (weighted average)
        total_score = (keyword_score * 0.4 + semantic_score * 0.6) if semantic_score > 0 else keyword_score
        score_breakdown["total_score"] = min(total_score, question.points)
        
        # Generate feedback
        score_breakdown["feedback"] = self._generate_feedback(total_score / question.points, question)
        
        return score_breakdown
    
    def _calculate_keyword_score(self, question: Question, user_answer: str) -> float:
        """Calculate score based on keyword presence"""
        user_answer_lower = user_answer.lower()
        keyword_matches = sum(1 for keyword in question.keywords if keyword.lower() in user_answer_lower)
        return (keyword_matches / len(question.keywords)) * question.points
    
    def _calculate_semantic_similarity(self, question: Question, user_answer: str) -> float:
        """Calculate semantic similarity score"""
        if not self.embedding_model:
            return 0
        
        try:
            # Get embeddings for ideal answer and user answer
            ideal_embedding = self.embedding_model.encode([question.ideal_answer])
            user_embedding = self.embedding_model.encode([user_answer])
            
            # Calculate cosine similarity
            similarity = np.dot(ideal_embedding[0], user_embedding[0]) / (
                np.linalg.norm(ideal_embedding[0]) * np.linalg.norm(user_embedding[0])
            )
            
            return max(0, similarity) * question.points
        except Exception as e:
            return 0
    
    def _generate_feedback(self, score_ratio: float, question: Question) -> str:
        """Generate contextual feedback based on score"""
        if score_ratio >= 0.8:
            return f"Excellent answer! You demonstrated strong understanding of {question.category}."
        elif score_ratio >= 0.6:
            return f"Good response! You covered the key concepts of {question.category}."
        elif score_ratio >= 0.4:
            return f"Fair answer. You might want to review {question.category} concepts in more detail."
        else:
            return f"This area needs improvement. I recommend studying {question.category} fundamentals."

class DatabaseManager:
    def __init__(self):
        self.init_database()
    
    def init_database(self):
        """Initialize SQLite database"""
        conn = sqlite3.connect('interview_data.db')
        cursor = conn.cursor()
        
        # Create tables
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS interview_sessions (
                session_id TEXT PRIMARY KEY,
                candidate_name TEXT,
                target_role TEXT,
                start_time TIMESTAMP,
                end_time TIMESTAMP,
                overall_score REAL,
                status TEXT
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS responses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id TEXT,
                question_id TEXT,
                question_text TEXT,
                user_answer TEXT,
                score REAL,
                max_score REAL,
                feedback TEXT,
                timestamp TIMESTAMP,
                FOREIGN KEY (session_id) REFERENCES interview_sessions (session_id)
            )
        ''')
        
        conn.commit()
        conn.close()
    
    def save_session(self, session_data: Dict):
        """Save interview session data"""
        conn = sqlite3.connect('interview_data.db')
        cursor = conn.cursor()
        
        cursor.execute('''
            INSERT OR REPLACE INTO interview_sessions 
            (session_id, candidate_name, target_role, start_time, end_time, overall_score, status)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (
            session_data['session_id'],
            session_data.get('candidate_name', ''),
            session_data.get('target_role', ''),
            session_data.get('start_time'),
            session_data.get('end_time'),
            session_data.get('overall_score', 0),
            session_data.get('status', 'in_progress')
        ))
        
        conn.commit()
        conn.close()
    
    def save_response(self, response_data: Dict):
        """Save individual question response"""
        conn = sqlite3.connect('interview_data.db')
        cursor = conn.cursor()
        
        cursor.execute('''
            INSERT INTO responses 
            (session_id, question_id, question_text, user_answer, score, max_score, feedback, timestamp)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            response_data['session_id'],
            response_data['question_id'],
            response_data['question_text'],
            response_data['user_answer'],
            response_data['score'],
            response_data['max_score'],
            response_data['feedback'],
            datetime.now()
        ))
        
        conn.commit()
        conn.close()

def initialize_session_state():
    """Initialize Streamlit session state"""
    if 'session_id' not in st.session_state:
        st.session_state.session_id = str(uuid.uuid4())
    
    if 'interview_state' not in st.session_state:
        st.session_state.interview_state = InterviewState(
            session_id=st.session_state.session_id,
            phase="introduction",
            question_index=0,
            current_question=None,
            candidate_profile={},
            responses=[],
            scores={},
            start_time=datetime.now()
        )
    
    if 'messages' not in st.session_state:
        st.session_state.messages = []
    
    if 'interviewer' not in st.session_state:
        st.session_state.interviewer = ExcelInterviewer()
    
    if 'db_manager' not in st.session_state:
        st.session_state.db_manager = DatabaseManager()

def display_progress_sidebar():
    """Display interview progress in sidebar"""
    st.sidebar.header("Interview Progress")
    
    state = st.session_state.interview_state
    
    # Progress indicators
    phases = ["introduction", "basic_questions", "intermediate_questions", "advanced_questions", "summary"]
    current_phase_index = phases.index(state.phase) if state.phase in phases else 0
    progress = (current_phase_index + 1) / len(phases)
    
    st.sidebar.progress(progress)
    st.sidebar.write(f"Phase: {state.phase.title()}")
    st.sidebar.write(f"Questions answered: {len(state.responses)}")
    
    if state.responses:
        avg_score = np.mean([r['score'] for r in state.responses])
        st.sidebar.metric("Average Score", f"{avg_score:.1f}%")

def generate_feedback_report():
    """Generate comprehensive feedback report"""
    state = st.session_state.interview_state
    
    if not state.responses:
        st.warning("No responses to generate report from.")
        return
    
    st.header("📊 Interview Performance Report")
    
    # Calculate overall metrics
    total_score = sum(r['score'] for r in state.responses)
    max_possible = sum(r['max_score'] for r in state.responses)
    overall_percentage = (total_score / max_possible) * 100 if max_possible > 0 else 0
    
    # Performance summary
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Overall Score", f"{overall_percentage:.1f}%")
    with col2:
        st.metric("Questions Answered", len(state.responses))
    with col3:
        performance_level = "Excellent" if overall_percentage >= 80 else "Good" if overall_percentage >= 60 else "Needs Improvement"
        st.metric("Performance Level", performance_level)
    
    # Score by category
    category_scores = {}
    for response in state.responses:
        category = response.get('category', 'general')
        if category not in category_scores:
            category_scores[category] = {'total': 0, 'max': 0}
        category_scores[category]['total'] += response['score']
        category_scores[category]['max'] += response['max_score']
    
    # Category breakdown chart
    if category_scores:
        categories = list(category_scores.keys())
        percentages = [(category_scores[cat]['total'] / category_scores[cat]['max']) * 100 
                      for cat in categories]
        
        fig = px.bar(
            x=categories, 
            y=percentages,
            title="Performance by Category",
            labels={'x': 'Category', 'y': 'Score (%)'}
        )
        fig.update_layout(showlegend=False)
        st.plotly_chart(fig)
    
    # Detailed responses
    st.subheader("📝 Detailed Response Analysis")
    for i, response in enumerate(state.responses, 1):
        with st.expander(f"Question {i}: {response['question'][:100]}..."):
            st.write(f"**Your Answer:** {response['user_answer']}")
            st.write(f"**Score:** {response['score']:.1f}/{response['max_score']}")
            st.write(f"**Feedback:** {response['feedback']}")
    
    # Recommendations
    st.subheader("🎯 Personalized Recommendations")
    
    weak_categories = [cat for cat, scores in category_scores.items() 
                      if (scores['total'] / scores['max']) < 0.6]
    
    if weak_categories:
        st.write("**Areas for Improvement:**")
        for category in weak_categories:
            st.write(f"- {category.title()}: Consider additional practice with Excel {category} concepts")
    
    strong_categories = [cat for cat, scores in category_scores.items() 
                        if (scores['total'] / scores['max']) >= 0.8]
    
    if strong_categories:
        st.write("**Strengths:**")
        for category in strong_categories:
            st.write(f"- {category.title()}: Excellent understanding demonstrated")
    
    # Learning resources
    st.subheader("📚 Recommended Learning Resources")
    st.write("""
    - **Microsoft Excel Help Center**: Official documentation and tutorials
    - **ExcelJet**: Comprehensive Excel training and tips
    - **Coursera Excel Courses**: University-level Excel training
    - **YouTube - ExcelIsFun**: Free video tutorials for all levels
    - **LinkedIn Learning**: Professional Excel development courses
    """)

def main():
    st.set_page_config(
        page_title="ExcelAce AI Interviewer",
        page_icon="📊",
        layout="wide"
    )
    
    st.title("📊 ExcelAce AI Interviewer")
    st.markdown("### Intelligent Excel Skills Assessment for Finance, Operations & Analytics")
    
    # Initialize session state
    initialize_session_state()
    
    # Display progress sidebar
    display_progress_sidebar()
    
    # Main interview interface
    state = st.session_state.interview_state
    interviewer = st.session_state.interviewer
    
    # Handle different interview phases
    if state.phase == "introduction":
        handle_introduction_phase()
    elif state.phase in ["basic_questions", "intermediate_questions", "advanced_questions"]:
        handle_technical_phase()
    elif state.phase == "summary":
        handle_summary_phase()
    elif state.phase == "completed":
        generate_feedback_report()
    
    # Chat interface
    display_chat_interface()

def handle_introduction_phase():
    """Handle the introduction phase of the interview"""
    state = st.session_state.interview_state
    
    if not st.session_state.messages:
        intro_message = """
        👋 Hello! I'm ExcelAce Assistant, your AI-powered Excel interviewer. 
        
        I'm here to assess your Excel skills for Finance, Operations, and Data Analytics roles. 
        Here's what we'll cover in the next 20-30 minutes:
        
        1. **Introduction & Background** (3 minutes)
        2. **Technical Questions** - Progressive difficulty (15-20 minutes)
        3. **Practical Scenarios** (5 minutes)  
        4. **Summary & Feedback** (3-5 minutes)
        
        Let's start! Could you please tell me:
        - Your name
        - Your target role (Finance Analyst, Operations Analyst, or Data Analyst)
        - Your current Excel experience level (Beginner, Intermediate, or Advanced)
        """
        
        st.session_state.messages.append({
            "role": "assistant",
            "content": intro_message,
            "timestamp": datetime.now()
        })

def handle_technical_phase():
    """Handle technical question phases"""
    state = st.session_state.interview_state
    interviewer = st.session_state.interviewer
    
    # Determine current difficulty level
    difficulty_map = {
        "basic_questions": "basic",
        "intermediate_questions": "intermediate", 
        "advanced_questions": "advanced"
    }
    current_difficulty = difficulty_map[state.phase]
    
    # Get questions for current difficulty
    available_questions = interviewer.question_bank.get_questions_by_difficulty(current_difficulty)
    
    # Filter by role if profile is set
    if state.candidate_profile.get('target_role'):
        role_mapping = {
            'finance analyst': 'finance',
            'operations analyst': 'operations',
            'data analyst': 'analytics'
        }
        role = role_mapping.get(state.candidate_profile['target_role'].lower(), 'analytics')
        available_questions = [q for q in available_questions if role in q.role_specific]
    
    # Present next question if needed
    if not state.current_question and available_questions:
        if state.question_index < len(available_questions):
            state.current_question = available_questions[state.question_index]
            
            question_message = f"""
            **Question {len(state.responses) + 1} ({current_difficulty.title()} Level)**
            
            {state.current_question.text}
            
            Please provide a detailed answer demonstrating your knowledge and experience.
            """
            
            st.session_state.messages.append({
                "role": "assistant",
                "content": question_message,
                "timestamp": datetime.now()
            })

def handle_summary_phase():
    """Handle interview summary phase"""
    if not st.session_state.messages or st.session_state.messages[-1]["role"] != "assistant":
        summary_message = """
        🎉 Congratulations! You've completed the technical assessment portion.
        
        Let me analyze your responses and prepare your personalized feedback report.
        This will include:
        
        - Your overall performance score
        - Strengths and areas for improvement
        - Specific recommendations for skill development
        - Suggested learning resources
        
        Please click the button below to view your detailed report.
        """
        
        st.session_state.messages.append({
            "role": "assistant", 
            "content": summary_message,
            "timestamp": datetime.now()
        })
    
    if st.button("📊 Generate My Performance Report", type="primary"):
        st.session_state.interview_state.phase = "completed"
        st.rerun()

def display_chat_interface():
    """Display the main chat interface"""
    
    # Display chat messages
    for message in st.session_state.messages:
        with st.chat_message(message["role"]):
            st.write(message["content"])
    
    # Handle user input
    if prompt := st.chat_input("Type your response here..."):
        # Add user message to chat
        st.session_state.messages.append({
            "role": "user",
            "content": prompt,
            "timestamp": datetime.now()
        })
        
        # Process user input
        process_user_input(prompt)
        
        # Rerun to update the interface
        st.experimental_rerun()


def process_user_input(user_input: str):
    """Process user input and generate appropriate responses"""
    state = st.session_state.interview_state
    interviewer = st.session_state.interviewer
    
    if state.phase == "introduction":
        process_introduction_input(user_input)
    elif state.phase in ["basic_questions", "intermediate_questions", "advanced_questions"]:
        process_technical_answer(user_input)

def process_introduction_input(user_input: str):
    """Process introduction phase input to extract candidate profile"""
    state = st.session_state.interview_state
    
    # Simple extraction logic (can be enhanced with NLP)
    input_lower = user_input.lower()
    
    # Extract name (simple heuristic)
    if not state.candidate_profile.get('name'):
        # Look for common name indicators
        words = user_input.split()
        for i, word in enumerate(words):
            if word.lower() in ['name', 'i\'m', 'im', 'called'] and i + 1 < len(words):
                state.candidate_profile['name'] = words[i + 1].strip('.,!?')
                break
    
    # Extract role
    role_keywords = {
        'finance': ['finance', 'financial', 'accounting', 'budget'],
        'operations': ['operations', 'operational', 'process', 'supply'],
        'analytics': ['analytics', 'data', 'analysis', 'reporting']
    }
    
    for role, keywords in role_keywords.items():
        if any(keyword in input_lower for keyword in keywords):
            state.candidate_profile['target_role'] = f"{role} analyst"
            break
    
    # Extract experience level
    if 'beginner' in input_lower or 'basic' in input_lower or 'new' in input_lower:
        state.candidate_profile['experience_level'] = 'beginner'
    elif 'advanced' in input_lower or 'expert' in input_lower or 'senior' in input_lower:
        state.candidate_profile['experience_level'] = 'advanced'
    else:
        state.candidate_profile['experience_level'] = 'intermediate'
    
    # Check if we have enough information to proceed
    if (state.candidate_profile.get('target_role') and 
        state.candidate_profile.get('experience_level')):
        
        # Move to technical phase
        state.phase = "basic_questions"
        state.question_index = 0
        
        transition_message = f"""
        Perfect! Thank you for the information. 
        
        **Your Profile:**
        - Role: {state.candidate_profile.get('target_role', 'General').title()}
        - Experience Level: {state.candidate_profile.get('experience_level', 'Intermediate').title()}
        
        Now let's begin with the technical assessment. I'll start with some foundational questions 
        and gradually increase the difficulty based on your responses.
        
        Ready? Here's your first question:
        """
        
        st.session_state.messages.append({
            "role": "assistant",
            "content": transition_message,
            "timestamp": datetime.now()
        })
    else:
        # Ask for missing information
        missing_info = []
        if not state.candidate_profile.get('target_role'):
            missing_info.append("your target role (Finance, Operations, or Data Analyst)")
        if not state.candidate_profile.get('experience_level'):
            missing_info.append("your Excel experience level (Beginner, Intermediate, or Advanced)")
        
        followup_message = f"""
        Thanks for that information! I still need to know {' and '.join(missing_info)} 
        to customize the interview for you. Could you please provide these details?
        """
        
        st.session_state.messages.append({
            "role": "assistant",
            "content": followup_message,
            "timestamp": datetime.now()
        })

def process_technical_answer(user_input: str):
    """Process and evaluate technical answers"""
    state = st.session_state.interview_state
    interviewer = st.session_state.interviewer
    db_manager = st.session_state.db_manager
    
    if not state.current_question:
        return
    
    # Evaluate the answer
    evaluation = interviewer.evaluate_answer(state.current_question, user_input)
    
    # Store response
    response_data = {
        'session_id': state.session_id,
        'question_id': state.current_question.id,
        'question': state.current_question.text,
        'question_text': state.current_question.text,
        'user_answer': user_input,
        'score': evaluation['total_score'],
        'max_score': state.current_question.points,
        'feedback': evaluation['feedback'],
        'category': state.current_question.category
    }
    
    state.responses.append(response_data)
    
    # Save to database
    db_manager.save_response(response_data)
    
    # Generate AI feedback
    feedback_message = f"""
    {evaluation['feedback']}
    
    **Score: {evaluation['total_score']:.1f}/{state.current_question.points} points**
    
    The key concepts for this question include: {', '.join(state.current_question.keywords)}
    """
    
    st.session_state.messages.append({
        "role": "assistant",
        "content": feedback_message,
        "timestamp": datetime.now()
    })
    
    # Move to next question or phase
    advance_to_next_question()

def advance_to_next_question():
    """Advance to the next question or phase"""
    state = st.session_state.interview_state
    interviewer = st.session_state.interviewer
    
    # Clear current question
    state.current_question = None
    state.question_index += 1
    
    # Determine phase progression
    phase_questions = {
        "basic_questions": 3,
        "intermediate_questions": 3, 
        "advanced_questions": 2
    }
    
    current_phase_max = phase_questions.get(state.phase, 0)
    
    if state.question_index >= current_phase_max:
        # Move to next phase
        if state.phase == "basic_questions":
            state.phase = "intermediate_questions"
            state.question_index = 0
            
            transition_message = """
            Great job on the foundational questions! 🎯
            
            Now let's move to some intermediate-level Excel concepts. 
            These questions will test your ability to work with more complex formulas and scenarios.
            """
            
        elif state.phase == "intermediate_questions":
            state.phase = "advanced_questions"
            state.question_index = 0
            
            transition_message = """
            Excellent progress! 🚀
            
            For the final section, I'll present some advanced Excel scenarios. 
            These questions focus on optimization, automation, and complex problem-solving.
            """
            
        elif state.phase == "advanced_questions":
            state.phase = "summary"
            
            transition_message = """
            Outstanding work! You've completed all the technical questions. 🎉
            
            Let me prepare your comprehensive performance analysis...
            """
        
        st.session_state.messages.append({
            "role": "assistant",
            "content": transition_message,
            "timestamp": datetime.now()
        })

def create_sample_transcripts():
    """Create sample interview transcripts for demonstration"""
    
    st.header("📝 Sample Interview Transcripts")
    
    transcript_tabs = st.tabs(["High Performer", "Average Performer", "Beginner"])
    
    with transcript_tabs[0]:
        st.subheader("High Performer - Senior Finance Analyst Candidate")
        
        sample_high = """
**AI:** Hello! I'm ExcelAce Assistant. Could you tell me your name, target role, and Excel experience level?

**Candidate:** Hi! I'm Sarah Johnson. I'm interviewing for a Senior Finance Analyst position, and I'd consider myself advanced in Excel with about 6 years of experience.

**AI:** Perfect! Let's begin with technical questions. How would you use VLOOKUP to find customer information from a database?

**Candidate:** I'd use VLOOKUP to search for a value in the leftmost column and return corresponding data from another column. The syntax is =VLOOKUP(lookup_value, table_array, col_index_num, FALSE). I always use FALSE for exact match to avoid approximate matches. However, I actually prefer INDEX-MATCH for most lookups because it's more flexible and performs better with large datasets.

**AI:** Excellent answer! You demonstrated strong understanding of formulas. Score: 15/10 points. Now, explain INDEX-MATCH and why it might be preferred over VLOOKUP.

**Candidate:** INDEX-MATCH combines two functions - MATCH finds the position of a lookup value, and INDEX returns the value at that position. The advantage is that it can lookup left or right, doesn't break when columns are inserted, and is more efficient for large datasets since it doesn't have to search the entire table array. The formula structure is =INDEX(return_column, MATCH(lookup_value, lookup_column, 0)).

**AI:** Outstanding! Score: 15/15 points. For an advanced question: How would you build a financial model with scenario analysis?

**Candidate:** I'd start by creating a clear assumptions section with all key variables. Then build the calculation logic using those assumptions. For scenarios, I'd use Excel's Data Table feature for sensitivity analysis, or the Scenario Manager for discrete scenarios. I'd implement dynamic named ranges, use Goal Seek for reverse calculations, and create dashboard visualizations. Documentation is crucial - I always include assumption sources and model logic explanations.

**AI:** Exceptional response! Score: 24/25 points. You've demonstrated expert-level Excel skills with a score of 89%. Your strengths include advanced formulas, financial modeling, and best practices. You're well-prepared for senior finance roles.
"""
        st.text_area("Transcript", sample_high, height=400)
    
    with transcript_tabs[1]:
        st.subheader("Average Performer - Operations Analyst Candidate")
        
        sample_avg = """
**AI:** Hello! I'm ExcelAce Assistant. Could you tell me your name, target role, and Excel experience level?

**Candidate:** Hi, I'm Mike Chen. I'm applying for an Operations Analyst role. I'd say I'm intermediate with Excel.

**AI:** Great! How would you use VLOOKUP to find customer information from a database?

**Candidate:** VLOOKUP looks up data in a table. You use it like =VLOOKUP and then put in what you're looking for and the table. I think you need to put TRUE or FALSE at the end but I'm not sure which one.

**AI:** Good start! The structure is correct. For exact matches, we use FALSE. Score: 6/10 points. What's the difference between COUNT and COUNTA functions?

**Candidate:** COUNT counts numbers and COUNTA counts everything that's not empty, including text.

**AI:** Correct! Score: 8/8 points. How do you create a PivotTable?

**Candidate:** You select your data and go to Insert, then click PivotTable. Then you drag fields around to different areas to organize your data. I use it for summarizing sales data mostly.

**AI:** Good understanding of the process! Score: 10/12 points. For an intermediate question: How would you use SUMIFS for multiple criteria?

**Candidate:** SUMIFS adds up cells based on conditions. You specify the range to sum and then the criteria. I'm not sure about the exact syntax for multiple conditions though.

**AI:** You understand the concept! The syntax is =SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2). Score: 8/15 points. Your overall score is 64%. You have solid foundational skills but would benefit from practicing advanced formulas and functions.
"""
        st.text_area("Transcript", sample_avg, height=400)
    
    with transcript_tabs[2]:
        st.subheader("Beginner - Entry Level Candidate")
        
        sample_beginner = """
**AI:** Hello! I'm ExcelAce Assistant. Could you tell me your name, target role, and Excel experience level?

**Candidate:** I'm Jessica Lee. I'm new to data analysis and would like an entry-level position. I'm pretty new to Excel.

**AI:** Welcome! How would you use VLOOKUP to find customer information from a database?

**Candidate:** I've heard of VLOOKUP but I'm not really sure how to use it. I think it looks up data somehow?

**AI:** That's okay! VLOOKUP searches for data in tables. Score: 2/10 points. Let's try something simpler. What's the difference between COUNT and COUNTA?

**Candidate:** Um, I'm not sure. Do they both count things?

**AI:** Yes, they do count! COUNT counts only numbers, while COUNTA counts all non-empty cells. Score: 3/8 points. Have you worked with PivotTables?

**Candidate:** No, I haven't used those yet. What are they for?

**AI:** PivotTables help summarize and analyze data. Score: 0/12 points. Let me ask about basic formulas: How would you add up a column of numbers?

**Candidate:** I would use the SUM function! Like =SUM(A1:A10) to add cells A1 through A10.

**AI:** Excellent! That's exactly right! Score: 8/8 points. Your overall score is 33%. You're just starting your Excel journey! I recommend beginning with basic formulas, then moving to functions like VLOOKUP and PivotTables. Consider taking a beginner Excel course.
"""
        st.text_area("Transcript", sample_beginner, height=400)

def create_deployment_guide():
    """Create deployment guide"""
    
    st.header("🚀 Deployment Guide")
    
    deployment_guide = """
# ExcelAce AI Interviewer - Deployment Guide

## Prerequisites
- Python 3.8 or higher
- Git
- Streamlit account (free)
- Hugging Face account (free)

## Local Development Setup

1. **Clone the repository:**
```bash
git clone <your-repo-url>
cd excel-ai-interviewer
```

2. **Create virtual environment:**
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\\Scripts\\activate
```

3. **Install dependencies:**
```bash
pip install -r requirements.txt
```

4. **Create requirements.txt:**
```
streamlit>=1.28.0
sentence-transformers>=2.2.2
pandas>=2.0.0
plotly>=5.15.0
requests>=2.31.0
sqlite3
numpy>=1.24.0
```

5. **Set up environment variables:**
Create `.streamlit/secrets.toml`:
```toml
[secrets]
HUGGINGFACE_API_KEY = "your_huggingface_api_key_here"
```

6. **Run locally:**
```bash
streamlit run app.py
```

## Deployment to Streamlit Cloud

1. **Push to GitHub:**
```bash
git add .
git commit -m "Initial commit"
git push origin main
```

2. **Deploy on Streamlit Cloud:**
- Go to https://share.streamlit.io/
- Connect your GitHub account
- Select your repository
- Add secrets in the app settings:
  - `HUGGINGFACE_API_KEY`: Your Hugging Face API key

3. **Configure deployment:**
- Main file: `app.py`
- Python version: 3.9
- Auto-deploy on GitHub updates

## Alternative Deployment Options

### Heroku
```bash
# Create Procfile
echo "web: sh setup.sh && streamlit run app.py" > Procfile

# Create setup.sh
echo "mkdir -p ~/.streamlit/" > setup.sh
echo "echo \"[server]\" > ~/.streamlit/config.toml" >> setup.sh
echo "echo \"headless = true\" >> ~/.streamlit/config.toml" >> setup.sh
echo "echo \"port = $PORT\" >> ~/.streamlit/config.toml" >> setup.sh

# Deploy to Heroku
heroku create your-app-name
heroku config:set HUGGINGFACE_API_KEY=your_key
git push heroku main
```

### Docker
```dockerfile
FROM python:3.9-slim

WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt

COPY . .

EXPOSE 8501

CMD ["streamlit", "run", "app.py", "--server.port=8501", "--server.address=0.0.0.0"]
```

## Production Considerations

1. **Security:**
- Use environment variables for API keys
- Implement rate limiting
- Add user authentication if needed

2. **Performance:**
- Cache model loading with @st.cache_resource
- Optimize database queries
- Consider using Redis for session management

3. **Monitoring:**
- Add logging with Python's logging module
- Monitor API usage and costs
- Set up error tracking (e.g., Sentry)

4. **Scaling:**
- Use connection pooling for database
- Consider horizontal scaling for high traffic
- Implement load balancing if needed
"""
    
    st.markdown(deployment_guide)

# Add to main function
def main():
    st.set_page_config(
        page_title="ExcelAce AI Interviewer",
        page_icon="📊",
        layout="wide"
    )
    
    # Navigation
    page = st.sidebar.selectbox(
        "Navigate",
        ["🎯 Interview"]
    )
    
    if page == "🎯 Interview":
        st.title("📊 ExcelAce AI Interviewer")
        st.subheader("Intelligent Excel Skills Assessment for Finance, Operations & Analytics")
        
        # Initialize session state
        initialize_session_state()
        
        # Display progress sidebar
        display_progress_sidebar()
        
        # Main interview interface
        state = st.session_state.interview_state
        
        # Handle different interview phases
        if state.phase == "introduction":
            handle_introduction_phase()
        elif state.phase in ["basic_questions", "intermediate_questions", "advanced_questions"]:
            handle_technical_phase()
        elif state.phase == "summary":
            handle_summary_phase()
        elif state.phase == "completed":
            generate_feedback_report()
        
        # Chat interface
        display_chat_interface()
    
    elif page == "📝 Sample Transcripts":
        create_sample_transcripts()
    
    elif page == "🚀 Deployment Guide":
        create_deployment_guide()

if __name__ == "__main__":
    main()