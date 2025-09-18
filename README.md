# 📊 ExcelAce AI Interviewer

An intelligent, AI-powered Excel skills assessment system designed to streamline technical interviews for Finance, Operations, and Data Analytics positions.

![ExcelAce Demo](https://img.shields.io/badge/Status-Production%20Ready-green)
![Python](https://img.shields.io/badge/Python-3.9+-blue)
![Streamlit](https://img.shields.io/badge/Streamlit-1.28+-red)
![License](https://img.shields.io/badge/License-MIT-yellow)

## 🌟 Features

### Core Functionality
- **🤖 Intelligent Conversational Interface**: Natural language interaction with AI interviewer
- **📈 Progressive Difficulty Assessment**: Adaptive questioning based on performance
- **🎯 Role-Specific Customization**: Tailored questions for Finance, Operations, and Analytics roles
- **📊 Real-time Performance Tracking**: Live scoring and progress monitoring
- **📋 Comprehensive Feedback Reports**: Detailed analysis with personalized recommendations

### Advanced Capabilities
- **🧠 Semantic Answer Evaluation**: Uses sentence transformers for intelligent scoring
- **🔄 State Management**: Maintains interview context throughout the session
- **📚 Expandable Question Bank**: Easy addition of new questions and categories
- **💾 Session Persistence**: SQLite database for storing interview data
- **📈 Analytics Dashboard**: Performance insights and trends

## 🚀 Quick Start

### Prerequisites
- Python 3.9 or higher
- Git
- Hugging Face account (free)
- Streamlit Cloud account (optional, for deployment)

### Local Installation

1. **Clone the repository**
```bash
git clone https://github.com/your-username/excel-ai-interviewer.git
cd excel-ai-interviewer
```

2. **Create virtual environment**
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

3. **Install dependencies**
```bash
pip install -r requirements.txt
```

4. **Set up configuration**
Create `.streamlit/secrets.toml`:
```toml
[secrets]
HUGGINGFACE_API_KEY = "your_hugging_face_api_key"
```

5. **Run the application**
```bash
streamlit run app.py
```

The app will be available at `http://localhost:8501`

## 🌐 Live Demo

**[Try ExcelAce AI Interviewer](https://excel-ai-interviewer.streamlit.app)** *(Replace with your actual deployment URL)*

## 🏗️ System Architecture

```mermaid
graph TB
    A[Streamlit UI] --> B[Interview Engine]
    B --> C[Question Bank]
    B --> D[AI Evaluator]
    D --> E[Sentence Transformers]
    D --> F[Hugging Face API]
    B --> G[State Manager]
    G --> H[SQLite Database]
    B --> I[Report Generator]
    I --> J[Plotly Charts]
```

### Key Components

- **Frontend**: Streamlit-based chat interface
- **AI Engine**: Hugging Face transformers for conversation and evaluation
- **Evaluation System**: Multi-modal scoring using semantic similarity and keyword matching
- **Database**: SQLite for session management and analytics
- **Visualization**: Plotly for interactive performance reports

## 📋 Interview Flow

### Phase 1: Introduction (2-3 minutes)
- AI introduction and process explanation
- Candidate profile collection (role, experience level)
- Interview customization based on profile

### Phase 2: Technical Assessment (15-20 minutes)
- **Basic Level**: Fundamental Excel functions (VLOOKUP, COUNT, PivotTables)
- **Intermediate Level**: Complex formulas (INDEX-MATCH, SUMIFS, Array formulas)
- **Advanced Level**: Financial modeling, automation, optimization

### Phase 3: Practical Scenarios (5 minutes)
- Role-specific situational questions
- Problem-solving approach assessment

### Phase 4: Summary & Feedback (3-5 minutes)
- Performance analysis and scoring
- Personalized improvement recommendations
- Learning resource suggestions

## 🧠 AI Evaluation System

### Multi-Modal Scoring
1. **Semantic Similarity** (60% weight)
   - Uses sentence transformers to compare answers with ideal responses
   - Handles variations in phrasing and terminology

2. **Keyword Matching** (40% weight)
   - Technical term recognition and context analysis
   - Domain-specific vocabulary assessment

### Performance Metrics
- Overall score with percentile ranking
- Category-wise breakdown (Formulas, Data Analysis, Automation, etc.)
- Difficulty progression tracking
- Time-to-completion analysis

## 📊 Sample Questions

### Basic Level
- "How would you use VLOOKUP to find customer information?"
- "What's the difference between COUNT and COUNTA functions?"
- "How do you create a basic PivotTable?"

### Intermediate Level
- "Explain INDEX-MATCH and its advantages over VLOOKUP"
- "How would you use SUMIFS for multiple criteria calculations?"
- "What are array formulas and when would you use them?"

### Advanced Level
- "Describe building a financial model with scenario analysis"
- "How would you automate data processing using Power Query?"
- "Explain Excel performance optimization for large datasets"

## 🔧 Configuration & Customization

### Adding New Questions
```python
new_question = Question(
    id="custom_001",
    text="Your question here",
    category="formulas",  # formulas, data_analysis, automation, etc.
    difficulty="intermediate",  # basic, intermediate, advanced
    ideal_answer="Expected answer",
    keywords=["keyword1", "keyword2"],
    role_specific=["finance", "analytics"],
    points=15
)
```

### Customizing Scoring
Modify weights in `ExcelInterviewer.evaluate_answer()`:
```python
# Adjust scoring weights
total_score = (keyword_score * 0.4 + semantic_score * 0.6)
```

### Role-Specific Customization
Add new roles in the question bank:
```python
role_specific: ["finance", "operations", "analytics", "your_new_role"]
```

## 🚀 Deployment Options

### Streamlit Cloud (Recommended)
1. Push code to GitHub
2. Connect to [Streamlit Cloud](https://share.streamlit.io/)
3. Add secrets in app settings
4. Deploy automatically

### Heroku
```bash
heroku create your-app-name
heroku config:set HUGGINGFACE_API_KEY=your_key
git push heroku main
```

### Docker
```bash
docker build -t excel-interviewer .
docker run -p 8501:8501 -e HUGGINGFACE_API_KEY=your_key excel-interviewer
```

### Google Cloud Platform
```bash
gcloud app deploy app.yaml
```

## 📈 Performance & Scaling

### Current Performance
- **Response Time**: <2 seconds for evaluation
- **Concurrent Users**: Up to 100 (Streamlit Cloud free tier)
- **Database**: SQLite suitable for <1000 interviews/day
- **Model Loading**: Cached for optimal performance

### Scaling Recommendations
- **High Traffic**: Use PostgreSQL + Redis for session management
- **Global Deployment**: CDN for static assets, regional deployments
- **Enterprise**: Kubernetes orchestration with auto-scaling

## 🔒 Security & Privacy

### Data Protection
- No PII stored without explicit consent
- Session data automatically expires
- API keys secured using environment variables
- HTTPS encryption for all communications

### Compliance Considerations
- GDPR-compliant data handling
- Audit trails for interview sessions
- Right to data deletion
- Transparent AI decision-making

## 🧪 Testing & Quality Assurance

### Automated Testing
```bash
pytest tests/ -v --cov=app
```

### Manual Testing Checklist
- [ ] Complete interview flow (all phases)
- [ ] Answer evaluation accuracy
- [ ] Report generation
- [ ] Session persistence
- [ ] Mobile responsiveness

### Performance Testing
- Load testing with multiple concurrent users
- Database performance under stress
- API response time monitoring

## 🤝 Contributing

### Development Workflow
1. Fork the repository
2. Create feature branch: `git checkout -b feature/new-feature`
3. Make changes and test thoroughly
4. Submit pull request with detailed description

### Adding Questions
1. Follow the Question dataclass structure
2. Include comprehensive keywords
3. Test with multiple answer variations
4. Update documentation

### Code Standards
- Python PEP 8 compliance
- Type hints for all functions
- Comprehensive docstrings
- Unit tests for new features

## 📚 Learning Resources

### For Candidates
- [Microsoft Excel Help Center](https://support.microsoft.com/excel)
- [ExcelJet Tutorials](https://exceljet.net/)
- [Coursera Excel Courses](https://coursera.org/excel)

### For Developers
- [Streamlit Documentation](https://docs.streamlit.io/)
- [Hugging Face Transformers](https://huggingface.co/docs/transformers)
- [Sentence Transformers](https://www.sbert.net/)

## 🐛 Troubleshooting

### Common Issues

**"Model loading failed"**
- Check internet connection
- Verify Hugging Face API key
- Try restarting the application

**"Database error"**
- Ensure write permissions in app directory
- Check disk space availability
- Reset database: `rm interview_data.db`

**"Slow response times"**
- Check API rate limits
- Consider caching model locally
- Optimize database queries

## 📊 Roadmap

### Version 2.0 (Q1 2024)
- [ ] Voice interview capability
- [ ] Multi-language support
- [ ] Advanced analytics dashboard
- [ ] Integration with ATS systems

### Version 2.5 (Q2 2024)
- [ ] VBA code evaluation
- [ ] Screen sharing for practical demos
- [ ] Team interview coordination
- [ ] Advanced reporting APIs

### Version 3.0 (Q3 2024)
- [ ] ML-powered question generation
- [ ] Predictive performance modeling
- [ ] Industry-specific question sets
- [ ] Enterprise SSO integration

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- **Hugging Face** for providing free access to transformer models
- **Streamlit** for the excellent rapid prototyping framework
- **Sentence Transformers** for semantic similarity capabilities
- **The Excel Community** for inspiration and question ideas

## 📞 Support

### Documentation
- [Wiki](https://github.com/your-username/excel-ai-interviewer/wiki)
- [FAQ](https://github.com/your-username/excel-ai-interviewer/wiki/FAQ)
- [API Reference](https://github.com/your-username/excel-ai-interviewer/wiki/API)

### Community
- [GitHub Discussions](https://github.com/your-username/excel-ai-interviewer/discussions)
- [Discord Server](https://discord.gg/your-server)
- [Twitter](https://twitter.com/your-handle)

### Commercial Support
For enterprise deployments and custom features:
- Email: support@excelace.ai
- LinkedIn: [Your LinkedIn Profile]

---

**⭐ If you find this project helpful, please give it a star on GitHub!**

[![Star History Chart](https://api.star-history.com/svg?repos=your-username/excel-ai-interviewer&type=Date)](https://star-history.com/#your-username/excel-ai-interviewer&Date)