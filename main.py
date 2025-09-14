"""
Flexible batch scoring system with dynamic rubric parsing
- Automatically detects scoring criteria and score scales from rubric
- Supports various rubric formats (text, tables, confusion matrix)
- Dynamically generates prompts based on detected criteria
- Handles multiple tasks and flexible sample data formats
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Any
import pandas as pd
from langchain_openai import ChatOpenAI
from langchain_core.prompts import ChatPromptTemplate
from dotenv import load_dotenv, find_dotenv

try:
    from docx import Document  # python-docx
except Exception as e:
    raise RuntimeError("Please install python-docx: pip install python-docx") from e

# Load API keys & config from .env
load_dotenv(find_dotenv(), override=False)

# -----------------------------
# Dynamic Configuration Classes
# -----------------------------

class ScoringConfig:
    """Dynamic scoring configuration based on parsed rubric"""
    def __init__(self):
        self.criteria: List[str] = []
        self.score_scale: Tuple[int, int] = (1, 5)  # (min, max)
        self.criteria_count: int = 0
        self.score_range: int = 0
        
    def update_from_parsed(self, criteria: List[str], score_scale: Tuple[int, int]):
        self.criteria = criteria
        self.score_scale = score_scale
        self.criteria_count = len(criteria)
        self.score_range = score_scale[1] - score_scale[0] + 1
        
    def get_score_fields(self) -> List[str]:
        """Get dynamic score field names (score_1, score_2, ...)"""
        return [f"score_{i+1}" for i in range(self.criteria_count)]
    
    def get_reason_fields(self) -> List[str]:
        """Get dynamic reason field names (reason_1, reason_2, ...)"""
        return [f"reason_{i+1}" for i in range(self.criteria_count)]

class TaskInfo:
    """Task information extracted from document"""
    def __init__(self):
        self.tasks: List[str] = []
        self.task_descriptions: Dict[str, str] = {}
        
    def add_task(self, task_id: str, description: str):
        self.tasks.append(task_id)
        self.task_descriptions[task_id] = description

# -----------------------------
# Dynamic Document Parser
# -----------------------------

class FlexibleDocumentParser:
    """Flexible parser that adapts to different document formats"""
    
    def __init__(self):
        self.scoring_config = ScoringConfig()
        self.task_info = TaskInfo()
        
    def parse_document(self, docx_path: Path) -> Tuple[Dict[str, Any], List[Dict], TaskInfo]:
        """Main parsing function that extracts all information"""
        doc = Document(str(docx_path))
        full_text = "\n".join([p.text for p in doc.paragraphs])
        
        # Parse rubric and extract scoring configuration
        rubric_data = self._parse_rubric(full_text)
        
        # Parse tasks
        self._parse_tasks(full_text)
        
        # Parse sample data
        sample_data = self._parse_sample_data(full_text)
        
        return rubric_data, sample_data, self.task_info
    
    def _parse_rubric(self, text: str) -> Dict[str, Any]:
        """Parse rubric and extract scoring criteria and scale"""
        # Try to find rubric section
        rubric_section = self._extract_section(text, ["rubric", "평가 기준", "루브릭", "채점 기준"])
        
        if not rubric_section:
            print("Warning: No rubric section found, using default configuration")
            return {"criteria": ["Content & Task Performance", "Language Use"], "score_scale": (1, 5)}
        
        # Use LLM to parse rubric structure
        rubric_analysis = self._analyze_rubric_with_llm(rubric_section)
        
        # Update scoring configuration
        criteria = rubric_analysis.get("criteria", ["Content & Task Performance", "Language Use"])
        score_scale = tuple(rubric_analysis.get("score_scale", [1, 5]))
        self.scoring_config.update_from_parsed(criteria, score_scale)
        
        return {
            "criteria": criteria,
            "score_scale": score_scale,
            "rubric_text": rubric_section
        }
    
    def _parse_tasks(self, text: str) -> None:
        """Parse tasks from document"""
        # Look for task patterns
        task_patterns = [
            r"task\s*(\d+)", r"과업\s*(\d+)", r"과제\s*(\d+)", 
            r"writing\s*task\s*(\d+)", r"작문\s*과업\s*(\d+)"
        ]
        
        tasks_found = set()
        for pattern in task_patterns:
            matches = re.finditer(pattern, text, re.IGNORECASE)
            for match in matches:
                task_id = match.group(1)
                tasks_found.add(task_id)
        
        # Extract task descriptions
        for task_id in tasks_found:
            task_desc = self._extract_task_description(text, task_id)
            self.task_info.add_task(task_id, task_desc)
    
    def _parse_sample_data(self, text: str) -> List[Dict]:
        """Parse sample data from various formats"""
        # Try JSON format first
        json_samples = self._extract_json_samples(text)
        if json_samples:
            return json_samples
        
        # Try table format
        table_samples = self._extract_table_samples(text)
        if table_samples:
            return table_samples
        
        # Try text format
        text_samples = self._extract_text_samples(text)
        return text_samples
    
    def _extract_section(self, text: str, keywords: List[str]) -> str:
        """Extract a section based on keywords"""
        for keyword in keywords:
            pattern = rf"{keyword}[:\s]*(.*?)(?=\n\n|\n[A-Z]|\n[가-힣]|$)"
            match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
            if match:
                return match.group(1).strip()
        return ""
    
    def _analyze_rubric_with_llm(self, rubric_text: str) -> Dict[str, Any]:
        """Use LLM to analyze rubric structure"""
        analysis_prompt = f"""
        Analyze this rubric and extract:
        1. List of scoring criteria (e.g., ["Content", "Language Use"])
        2. Score scale range (e.g., [1, 5] for 1-5 scale)
        
        Rubric text:
        {rubric_text}
        
        Return JSON format:
        {{
            "criteria": ["criterion1", "criterion2", ...],
            "score_scale": [min_score, max_score]
        }}
        """
        
        try:
            llm = ChatOpenAI(model="gpt-4o-mini", temperature=0.0)
            response = llm.invoke(analysis_prompt)
            result = json.loads(response.content)
            return result
        except Exception as e:
            print(f"Warning: LLM rubric analysis failed: {e}")
            return {"criteria": ["Content & Task Performance", "Language Use"], "score_scale": [1, 5]}
    
    def _extract_task_description(self, text: str, task_id: str) -> str:
        """Extract description for a specific task"""
        patterns = [
            rf"task\s*{task_id}[:\s]*(.*?)(?=\n\n|\n[A-Z]|\n[가-힣]|$)",
            rf"과업\s*{task_id}[:\s]*(.*?)(?=\n\n|\n[A-Z]|\n[가-힣]|$)",
            rf"과제\s*{task_id}[:\s]*(.*?)(?=\n\n|\n[A-Z]|\n[가-힣]|$)"
        ]
        
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
            if match:
                return match.group(1).strip()
        
        return f"Task {task_id}"
    
    def _extract_json_samples(self, text: str) -> List[Dict]:
        """Extract samples from JSON format"""
        try:
            # Look for JSON-like content
            json_pattern = r'\{[^{}]*"score"[^{}]*"sample_essay"[^{}]*"rationale"[^{}]*\}'
            json_matches = re.findall(json_pattern, text, re.DOTALL)
            
            if json_matches:
                samples = []
                for match in json_matches:
                    try:
                        sample = json.loads(match)
                        samples.append(sample)
                    except:
                        continue
                return samples
        except:
            pass
        return []
    
    def _extract_table_samples(self, text: str) -> List[Dict]:
        """Extract samples from table format"""
        # Look for table patterns
        table_patterns = [
            r"점수\s*작문\s*채점근거",
            r"score\s*sample\s*rationale",
            r"점수\s*샘플\s*근거"
        ]
        
        for pattern in table_patterns:
            if re.search(pattern, text, re.IGNORECASE):
                # Extract table data
                return self._parse_table_data(text, pattern)
        
        return []
    
    def _parse_table_data(self, text: str, header_pattern: str) -> List[Dict]:
        """Parse table data into sample format"""
        # This is a simplified table parser
        # In practice, you might want to use pandas or more sophisticated parsing
        lines = text.split('\n')
        samples = []
        
        for line in lines:
            if re.search(r'\d+\s+.*\s+.*', line):  # Simple pattern matching
                parts = line.split('\t') if '\t' in line else line.split()
                if len(parts) >= 3:
                    try:
                        score = int(parts[0])
                        essay = ' '.join(parts[1:-1])
                        rationale = parts[-1]
                        samples.append({
                            "score": score,
                            "sample_essay": essay,
                            "rationale": rationale
                        })
                    except:
                        continue
        
        return samples
    
    def _extract_text_samples(self, text: str) -> List[Dict]:
        """Extract samples from text format"""
        # Look for sample patterns
        sample_pattern = r"점수\s*(\d+)[:\s]*(.*?)(?:채점근거|rationale)[:\s]*(.*?)(?=\n\n|\n점수|$)"
        matches = re.finditer(sample_pattern, text, re.IGNORECASE | re.DOTALL)
        
        samples = []
        for match in matches:
            score = int(match.group(1))
            essay = match.group(2).strip()
            rationale = match.group(3).strip()
            samples.append({
                "score": score,
                "sample_essay": essay,
                "rationale": rationale
            })
        
        return samples

# -----------------------------
# Dynamic Prompt Generator
# -----------------------------

class DynamicPromptGenerator:
    """Generate prompts dynamically based on scoring configuration"""
    
    def __init__(self, scoring_config: ScoringConfig):
        self.config = scoring_config
    
    def generate_stage1_prompt(self) -> str:
        """Generate Stage 1 prompt for preliminary scoring"""
        criteria_list = "\n".join([f"  {i+1}. {criterion} → output as `score_{i+1}`, `reason_{i+1}`" 
                                  for i, criterion in enumerate(self.config.criteria)])
        
        score_range = f"{self.config.score_scale[0]}–{self.config.score_scale[1]}"
        
        return f"""
        You are a rater scoring English compositions written by very beginning-level second-language learners.
        Your role is to assign preliminary scores strictly according to the rubric and task requirements.

        Scoring framework
        - {self.config.criteria_count} scoring criteria:
        {criteria_list}
        - Score scale: {score_range}.
        - 0 = Unscorable (e.g., excessive Korean or shorter than the required minimum word count).

        Preliminary scoring procedure
        1. Carefully read the rubric and task requirements in [RUBRIC & TASK REQUIREMENTS].
        2. Based only on this rubric and task requirements, assign preliminary scores.
        3. Provide brief Korean justification for each score.

        Grounding rules
        - Use only [Knowledge] provided below
        - Base your scoring strictly on rubric criteria
        - If unscorable, output `0` for all scores with reason "자료 부족으로 채점 불가"

        Output format
        Return output in valid JSON only, strictly following this schema:
        {{{{
            {self._generate_json_schema()}
        }}}}

        [RUBRIC & TASK REQUIREMENTS — REQUIRED REFERENCE]
        {{rubric_task_ctx}}
        """
    
    def generate_stage2_prompt(self) -> str:
        """Generate Stage 2 prompt for final scoring"""
        criteria_list = "\n".join([f"  {i+1}. {criterion} → output as `score_{i+1}`, `reason_{i+1}`" 
                                  for i, criterion in enumerate(self.config.criteria)])
        
        score_range = f"{self.config.score_scale[0]}–{self.config.score_scale[1]}"
        
        return f"""
        You are a rater scoring English compositions written by very beginning-level second-language learners.
        Your role is to assign final scores using both rubric criteria and sample-based calibration.

        Scoring framework
        - {self.config.criteria_count} scoring criteria:
        {criteria_list}
        - Score scale: {score_range}.
        - 0 = Unscorable (e.g., excessive Korean or shorter than the required minimum word count).

        Final scoring procedure
        1. Review the rubric and task requirements in [RUBRIC & TASK REQUIREMENTS].
        2. Examine the provided samples that are most relevant to your preliminary scores.
        3. **Sample comparison for calibration**:
           - Compare the student text's characteristics with sample texts at similar score levels
           - Does the current text show similar patterns as the sample texts?
           - Are the scoring rationales from samples applicable to the current text?
        4. **Calibrated scoring**:
           - Adjust scores ONLY if clear discrepancies exist between your assessment and comparable samples
           - If the text clearly outperforms/underperforms similar-scored samples, adjust accordingly
           - Maintain consistency with the sample scoring patterns
        5. Provide final scores with Korean justification referencing both rubric and sample comparisons.

        Grounding rules
        - Use both [RUBRIC & TASK REQUIREMENTS] and [TARGETED SAMPLES] provided below
        - Sample comparisons are REQUIRED for score calibration
        - Each justification must reference both rubric criteria AND sample-based calibration
        - If unscorable, output `0` for all scores with reason "자료 부족으로 채점 불가"

        Output format
        Return output in valid JSON only, strictly following this schema:
        {{{{
            {self._generate_json_schema()}
        }}}}

        [RUBRIC & TASK REQUIREMENTS — REQUIRED REFERENCE]
        {{rubric_task_ctx}}

        [TARGETED SAMPLES — REQUIRED CALIBRATION]
        {{targeted_samples}}
        """
    
    def _generate_json_schema(self) -> str:
        """Generate JSON schema based on criteria count"""
        score_fields = self.config.get_score_fields()
        reason_fields = self.config.get_reason_fields()
        
        schema_parts = []
        for score_field, reason_field in zip(score_fields, reason_fields):
            schema_parts.append(f'  "{score_field}": integer,\n  "{reason_field}": "string"')
        
        return ",\n".join(schema_parts)

# -----------------------------
# Flexible Scoring System
# -----------------------------

class FlexibleScoringSystem:
    """Main flexible scoring system"""
    
    def __init__(self):
        self.parser = FlexibleDocumentParser()
        self.scoring_config = None
        self.prompt_generator = None
        self.sample_data = []
        self.task_info = None
        
    def load_knowledge(self, docx_path: Path):
        """Load and parse knowledge document"""
        print("Loading and parsing knowledge document...")
        rubric_data, sample_data, task_info = self.parser.parse_document(docx_path)
        
        self.scoring_config = self.parser.scoring_config
        self.prompt_generator = DynamicPromptGenerator(self.scoring_config)
        self.sample_data = sample_data
        self.task_info = task_info
        
        print(f"Detected {self.scoring_config.criteria_count} scoring criteria: {self.scoring_config.criteria}")
        print(f"Score scale: {self.scoring_config.score_scale[0]}-{self.scoring_config.score_scale[1]}")
        print(f"Found {len(sample_data)} sample essays")
        print(f"Detected {len(task_info.tasks)} tasks: {task_info.tasks}")
        
    def organize_samples_by_score(self) -> Dict[int, List[Dict]]:
        """Organize samples by score level"""
        score_groups = {}
        for sample in self.sample_data:
            score = sample.get("score", 0)
            if score not in score_groups:
                score_groups[score] = []
            score_groups[score].append(sample)
        return score_groups
    
    def get_relevant_samples(self, score_groups: Dict[int, List[Dict]], target_score: int, max_samples: int = 3) -> List[Dict]:
        """Get samples relevant to target score"""
        relevant_samples = []
        
        # Try exact match first
        if target_score in score_groups:
            relevant_samples.extend(score_groups[target_score][:max_samples])
        
        # If not enough, try ±1
        if len(relevant_samples) < max_samples:
            for offset in [-1, 1]:
                adj_score = target_score + offset
                if adj_score in score_groups and self.scoring_config.score_scale[0] <= adj_score <= self.scoring_config.score_scale[1]:
                    needed = max_samples - len(relevant_samples)
                    relevant_samples.extend(score_groups[adj_score][:needed])
                    if len(relevant_samples) >= max_samples:
                        break
        
        return relevant_samples
    
    def compose_rubric_context(self, task_id: str) -> str:
        """Compose rubric context for a specific task"""
        # This would need to be implemented based on how tasks are stored
        # For now, return a placeholder
        return f"Task {task_id} rubric and requirements"
    
    def compose_targeted_context(self, task_id: str, preliminary_scores: List[int]) -> Tuple[str, str]:
        """Compose targeted context with relevant samples"""
        rubric_ctx = self.compose_rubric_context(task_id)
        
        # Get relevant samples for each criterion
        score_groups = self.organize_samples_by_score()
        all_samples = []
        
        for i, score in enumerate(preliminary_scores):
            samples = self.get_relevant_samples(score_groups, score, max_samples=2)
            if samples:
                all_samples.extend(samples)
        
        # Build sample context
        sample_context_parts = []
        if all_samples:
            sample_context_parts.append("=== RELEVANT SAMPLES ===")
            for i, sample in enumerate(all_samples[:6]):  # Limit to 6 samples
                essay_preview = sample.get("sample_essay", "")[:200] + "..." if len(sample.get("sample_essay", "")) > 200 else sample.get("sample_essay", "")
                rationale = sample.get("rationale", "")
                sample_context_parts.append(f"Example {sample.get('score', '?')}-{i+1}: \"{essay_preview}\"")
                sample_context_parts.append(f"Rationale: {rationale}")
        
        targeted_samples = "\n".join(sample_context_parts)
        return rubric_ctx, targeted_samples
    
    def safe_parse_json(self, text: str) -> Dict:
        """Safely parse JSON response"""
        text = (text or "").strip()
        try:
            return json.loads(text)
        except Exception:
            pass
        start = text.find("{")
        end = text.rfind("}")
        if start != -1 and end != -1 and end > start:
            try:
                return json.loads(text[start:end+1])
            except Exception:
                pass
        
        # Return default values based on criteria count
        result = {}
        for i in range(self.scoring_config.criteria_count):
            result[f"score_{i+1}"] = 0
            result[f"reason_{i+1}"] = "모델 출력이 JSON 형식이 아니어서 채점 결과를 파싱하지 못했습니다."
        return result
    
    def build_chains(self):
        """Build LLM chains for both stages"""
        stage1_prompt = self.prompt_generator.generate_stage1_prompt()
        stage2_prompt = self.prompt_generator.generate_stage2_prompt()
        
        llm = ChatOpenAI(model="gpt-4o-mini", temperature=0.0)
        
        stage1_chain = ChatPromptTemplate.from_messages([
            ("system", stage1_prompt),
            ("human", "과업 제목: Task {task_id}\n학생 글: {student_text}")
        ]) | llm
        
        stage2_chain = ChatPromptTemplate.from_messages([
            ("system", stage2_prompt),
            ("human", "과업 제목: Task {task_id}\n학생 글: {student_text}")
        ]) | llm
        
        return stage1_chain, stage2_chain
    
    def score_student(self, stage1_chain, stage2_chain, task_id: str, student_text: str) -> Dict[str, Any]:
        """Score a single student using two-stage process"""
        try:
            # Stage 1: Preliminary scoring
            rubric_ctx = self.compose_rubric_context(task_id)
            stage1_response = stage1_chain.invoke({
                "rubric_task_ctx": rubric_ctx,
                "task_id": task_id,
                "student_text": student_text
            })
            
            preliminary_result = self.safe_parse_json(stage1_response.content)
            preliminary_scores = [preliminary_result.get(f"score_{i+1}", 0) for i in range(self.scoring_config.criteria_count)]
            
            # Stage 2: Final scoring
            rubric_ctx, targeted_samples = self.compose_targeted_context(task_id, preliminary_scores)
            stage2_response = stage2_chain.invoke({
                "rubric_task_ctx": rubric_ctx,
                "targeted_samples": targeted_samples,
                "task_id": task_id,
                "student_text": student_text
            })
            
            final_result = self.safe_parse_json(stage2_response.content)
            return final_result
            
        except Exception as e:
            print(f"Error scoring student: {e}")
            # Return empty result for this student
            result = {}
            for i in range(self.scoring_config.criteria_count):
                result[f"score_{i+1}"] = None
                result[f"reason_{i+1}"] = f"채점 중 오류 발생: {str(e)}"
            return result

# -----------------------------
# Main Execution
# -----------------------------

if __name__ == "__main__":
    # File paths
    input_xlsx = Path("studentwritings.xlsx")
    knowledge_docx = Path("knowledge.docx")
    output_xlsx = Path("studentwritings_scored_flexible.xlsx")
    
    if not input_xlsx.exists():
        raise SystemExit(f"Excel not found: {input_xlsx}")
    if not knowledge_docx.exists():
        raise SystemExit(f"DOCX not found: {knowledge_docx}")
    
    # Initialize flexible scoring system
    scoring_system = FlexibleScoringSystem()
    scoring_system.load_knowledge(knowledge_docx)
    
    # Build chains
    stage1_chain, stage2_chain = scoring_system.build_chains()
    
    # Load student data
    df = pd.read_excel(input_xlsx)
    required_columns = ["task", "text"]
    for col in required_columns:
        if col not in df.columns:
            raise SystemExit(f"Excel is missing required column: {col}")
    
    # Prepare result columns
    score_columns = scoring_system.scoring_config.get_score_fields()
    reason_columns = scoring_system.scoring_config.get_reason_fields()
    
    # Initialize result lists
    result_lists = {col: [] for col in score_columns + reason_columns}
    
    print(f"Processing {len(df)} student writings with flexible scoring...")
    
    # Process each student
    for idx, row in df.iterrows():
        task_id = str(row.get("task", "")).strip() or "1"
        text = str(row.get("text", ""))
        
        print(f"  Student {idx+1}: Task {task_id}")
        
        # Score student
        result = scoring_system.score_student(stage1_chain, stage2_chain, task_id, text)
        
        # Store results
        for col in score_columns + reason_columns:
            result_lists[col].append(result.get(col, None))
        
        if (idx + 1) % 5 == 0:
            print(f"Processed {idx + 1}/{len(df)} writings...")
    
    # Add results to dataframe
    for col in score_columns + reason_columns:
        df[col] = result_lists[col]
    
    # Save results
    df.to_excel(output_xlsx, index=False)
    print(f"Flexible scoring completed! Saved: {output_xlsx} (rows: {len(df)})")
    
    # Print summary
    print(f"\nScoring Summary:")
    for col in score_columns:
        valid_scores = df[col].dropna()
        if len(valid_scores) > 0:
            print(f"  {col}: {valid_scores.min()}-{valid_scores.max()} (mean: {valid_scores.mean():.2f})")
        else:
            print(f"  {col}: No valid scores")
