# Flexible English Writing Scoring System

A flexible, AI-powered scoring system that automatically adapts to different rubric formats and scoring criteria for English writing assessment.

## 🌟 Features

- **Dynamic Rubric Parsing**: Automatically detects scoring criteria from various rubric formats (text, tables, confusion matrix)
- **Flexible Score Scales**: Supports different scoring ranges (1-5, 1-4, 0-10, etc.)
- **Two-Stage Scoring Process**: 
  - Stage 1: Preliminary scoring using rubric only
  - Stage 2: Final scoring with sample-based calibration
- **Multiple Sample Formats**: Supports JSON, table, and text-based sample data
- **Automatic Task Detection**: Identifies different writing tasks from documents
- **Robust Error Handling**: Continues processing even if individual items fail

## 🚀 Quick Start

### Prerequisites
- Python 3.8 or higher
- OpenAI API key

### Installation

1. Clone the repository:
```bash
git clone <your-repo-url>
cd flexible-scoring-system
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

3. Set up environment variables:
```bash
# Create .env file
echo "OPENAI_API_KEY=your_api_key_here" > .env
```

4. Prepare your files:
   - `knowledge.docx`: Contains rubric, task requirements, and sample essays
   - `studentwritings.xlsx`: Contains student essays with columns: `task`, `text`

5. Run the scoring system:
```bash
python main.py
```

## 📋 Input File Formats

### Knowledge Document (knowledge.docx)
The system automatically detects and parses:
- **Rubric sections**: Look for keywords like "rubric", "평가 기준", "루브릭"
- **Task requirements**: Look for "task requirements", "과업", "과제"
- **Sample essays**: Supports multiple formats:
  - JSON format: `{"score": 3, "sample_essay": "...", "rationale": "..."}`
  - Table format: Columns with "점수", "작문", "채점근거"
  - Text format: "점수 3: [essay] 채점근거: [rationale]"

### Student Data (studentwritings.xlsx)
Required columns:
- `task`: Task identifier (e.g., "1", "2", "Task 1")
- `text`: Student essay text

## 🔧 How It Works

1. **Document Analysis**: The system uses LLM to analyze the knowledge document and extract:
   - Number of scoring criteria
   - Score scale range
   - Task descriptions
   - Sample essay data

2. **Dynamic Prompt Generation**: Creates scoring prompts based on detected criteria and scale

3. **Two-Stage Scoring**:
   - **Stage 1**: Preliminary scoring using only rubric criteria
   - **Stage 2**: Final scoring with targeted sample comparison (±1 score range)

4. **Output**: Generates `studentwritings_scored_flexible.xlsx` with scores and detailed justifications

## 📊 Output Format

The system generates an Excel file with:
- Original student data
- `score_1`, `score_2`, ... : Scores for each criterion
- `reason_1`, `reason_2`, ... : Detailed justifications in Korean

## 🛠️ Customization

The system automatically adapts to different configurations, but you can also:

- Modify keyword patterns in the parser
- Adjust sample selection logic
- Customize prompt templates
- Add support for additional languages

## 📁 Project Structure

```
├── main.py              # Main execution file
├── test0913.py          # Original single-stage version
├── test0914.py          # Two-stage version (reference)
├── requirements.txt     # Python dependencies
├── README.md           # This file
└── .gitignore          # Git ignore rules
```

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Submit a pull request

## 📄 License

This project is open source and available under the MIT License.

## ⚠️ Important Notes

- Ensure your knowledge document follows the supported formats
- The system requires an OpenAI API key for LLM functionality
- Large datasets may incur significant API costs
- Always review generated scores for accuracy before using in production
