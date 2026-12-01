import os #folder bnany or environment var bnany k lye module import kiya ye wala
import json #data ko parse or serialize krny k lye 
import shutil #uploaded file ko disk p save krta h
import uvicorn # fast api ko live server p chlata h
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import HTMLResponse, PlainTextResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from pptx import Presentation
from groq import Groq
from dotenv import load_dotenv #.env sy key avlue pair enivronment load krny wala function

load_dotenv()

# Groq Client Initialization
GROQ_API_KEY = os.getenv("GROQ_API_KEY")
client = Groq(api_key=GROQ_API_KEY) #groq api deky groq object bnata h jo req bjta h

# Active Groq Model Name
MODEL_NAME = "openai/gpt-oss-20b" #groq model name stored in string variable
#FastAPI application instance banata hai aur uska API title set karta hai.
app = FastAPI(title="AI PPT Summarizer & Smart Quiz Engine (Groq)")
#Middleware ek intermediate layer hai jo user ki request aur server ke main endpoint k beh km krti h
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"], #sb orgins sy ay wali req ko allow krta h
    allow_credentials=True, #ye credentials/cookies k sth allow krta h
    allow_methods=["*"], #sb methods allow krta h htp GET POST
    allow_headers=["*"], #sb http header requests allow krta h
)

UPLOAD_DIR = "./uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)

SESSION_CACHE = {} #aik empty dictionary bnata h jo latest ppt text sumaries ko store krta h

# ==========================================
# 1. PPT PARSER ENGINE
# ==========================================
def extract_text_from_ppt(file_path: str) -> str: #creates str function takes file path str and return extracted text str
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

    prs = Presentation(file_path) #open file create  prs prsenation object
    extracted_text = [] #store each slide text inside this array

    for i, slide in enumerate(prs.slides, start=1):
        slide_content = [f"--- SLIDE {i} ---"] #create slide list and add headings
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    text = paragraph.text.strip() #extract text from para and remove sapces from start & and
                    if text: #checks for empty text
                        slide_content.append(text) #adds no empty text into slide content
        
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                slide_content.append(f"[Speaker Notes: {notes}]")

        extracted_text.append("\n".join(slide_content))

    return "\n\n".join(extracted_text)

# ==========================================
# 2. GROQ AI SERVICE (JSON MODE)
# ==========================================
def generate_ppt_summary(ppt_text: str, language: str) -> dict: #function that takes ppt sumary & language , return a dictionary dict
    lang_instruction = {
        "english": "Write the summary, definitions, key points, and examples strictly in formal English.",
        "roman_english": "Write the summary, definitions, key points, and examples in Roman English (Urdu written in English alphabets like 'Yeh ek concept hai...')."
    }.get(language, "Write in English.")

    prompt = f"""
    You are an expert AI Educator and Professor. Analyze the following PowerPoint presentation content.
    
    LANGUAGE REQUIREMENT:
    {lang_instruction}
    
    PPT CONTENT:
    {ppt_text}

    INSTRUCTIONS:
1. Extract core concepts topic-wise.
2. For each topic, provide:
  - Topic heading/name
  - Definition or clear explanation
  - Key bullet points
  - A real-world practical example
  - Mermaid.js flowchart syntax where visual flow adds value (e.g. graph TD; A-->B;)
    
    Return ONLY valid pure JSON matching this exact structure, with no extra markdown text:
    {{
        "title": "Presentation Title / Topic",
        "overview": "Brief high-level summary",
        "topics": [
            {{
                "topic_name": "Heading Name",
                "definition": "Clear definition of the topic",
                "key_points": ["Point 1", "Point 2"],
                "real_world_example": "Practical real-world example description",
                "mermaid_diagram": "graph TD; A[Start] --> B[Process];"
            }}
        ]
    }}
    """
    #model name or user ki prompt groq AI ko bhjta h
    response = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"} #AI KO BTATA H K OUTPUT JO H WO json mn DENA H
    )
    return json.loads(response.choices[0].message.content) #ai sY AYI HUE JSON String ko python dictionary mn convert krk return krta
#Quiz banane wala function banata hai jo PPT text, quiz type, difficulty level, aur questions ki limit leta hai.
def generate_quiz(ppt_text: str, quiz_type: str, difficulty: str, limit: int) -> dict:
    prompt = f"""
    Based on the following PPT content, create an educational evaluation quiz.
    
    QUIZ CONFIGURATION:
- Type: {quiz_type} (Options: 'mix', 'mcq', 'short_answer', 'true_false')
- Difficulty Level: {difficulty} (Easy, Medium, High)
- Number of Questions: {limit}
    
    PPT CONTENT:
    {ppt_text}

    RULES:
- Generate exactly {limit} questions matching the difficulty level '{difficulty}'.
- For 'mcq': provide 'options' array (4 options) and 'correct_answer'.
- For 'true_false': provide 'options' as ['True', 'False'] and 'correct_answer'.
- For 'short_answer': provide 'ideal_answer'.
- If 'mix': blend question types.
    
    Return ONLY valid pure JSON with exact structure:
    {{
        "quiz_type": "{quiz_type}",
        "questions": [
            {{
                "id": 1,
                "type": "mcq",
                "topic": "Topic Name from PPT",
                "question": "Question text",
                "options": ["Opt A", "Opt B", "Opt C", "Opt D"],
                "correct_answer": "Correct Option text",
                "ideal_answer": "Expected explanation if short answer"
            }}
        ]
    }}
    """
    #Groq ko prompt bhjta quiz k lye isko json mode mn set krta
    response = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"}
    )
    return json.loads(response.choices[0].message.content) #quiz SON response ko Python dictionary mein parse karke return karta hai.

def evaluate_quiz(ppt_text: str, user_submissions: list) -> dict: #quiz evaluate krny wala function
    #source ppt text or answers ko line 167 k ps bhjta hscore % weak area ye sari chzn json mn json format mn mangta h
    prompt = f""" 
    Evaluate student quiz performance based on PPT source content.
    
    SOURCE PPT TEXT:
    {ppt_text}
    
    USER SUBMISSIONS:
    {json.dumps(user_submissions)} 

    Provide detailed diagnostics on weak areas, overall preparedness percentage, and recommendations.
    
    Return ONLY valid pure JSON with exact structure:
    {{
        "overall_score_percentage": 75.0,
        "performance_summary": "Overall assessment statement",
        "topic_breakdown": [
            {{
                "topic": "Topic Name",
                "status": "Strong | Needs Improvement | Weak",
                "accuracy_percentage": 80.0,
                "feedback": "Specific feedback"
            }}
        ],
        "weak_areas_to_focus": ["Area 1", "Area 2"],
        "recommended_action_plan": ["Step 1 to revise", "Step 2"]
    }}
    """
    response = client.chat.completions.create(
        model=MODEL_NAME,
        messages=[{"role": "user", "content": prompt}],
        response_format={"type": "json_object"}
    )
    return json.loads(response.choices[0].message.content)

# ==========================================
# 3. FASTAPI ENDPOINTS
# ==========================================
@app.post("/api/upload-ppt")
async def upload_ppt(file: UploadFile = File(...), language: str = Form("english")):
    if not file.filename.endswith((".pptx", ".ppt")):
        raise HTTPException(status_code=400, detail="Only PowerPoint (.pptx) files are supported!")
    
    file_path = os.path.join(UPLOAD_DIR, file.filename) #checks for file extension if not pptx then error
    try:
        with open(file_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
            
        extracted_text = extract_text_from_ppt(file_path)
        if not extracted_text or not extracted_text.strip():
            raise HTTPException(status_code=400, detail="PPT contains no readable text.")
            #AI sy summery bnwata h or temporary tor isko session cache mn store krta h
        summary_result = generate_ppt_summary(extracted_text, language)
        SESSION_CACHE["latest_ppt_text"] = extracted_text
        SESSION_CACHE["latest_summary"] = summary_result
        
        return {"status": "success", "data": summary_result}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/generate-quiz")
async def create_quiz_endpoint(quiz_type: str = Form(...), difficulty: str = Form(...), limit: int = Form(...)):
    ppt_text = SESSION_CACHE.get("latest_ppt_text")
    if not ppt_text:
        raise HTTPException(status_code=400, detail="No PPT uploaded yet!")
        
    try:
        quiz = generate_quiz(ppt_text, quiz_type, difficulty, limit) #quiz limit type level
        SESSION_CACHE["latest_quiz"] = quiz
        return {"status": "success", "data": quiz}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

class QuizSubmission(BaseModel):
    submissions: list

@app.post("/api/evaluate-quiz")
async def evaluate_quiz_endpoint(payload: QuizSubmission):
    ppt_text = SESSION_CACHE.get("latest_ppt_text")
    if not ppt_text:
        raise HTTPException(status_code=400, detail="No PPT content found for evaluation.")
        
    try:
        report = evaluate_quiz(ppt_text, payload.submissions) # idr quiz AI evaluator ko dety jo k preparedness weak area ye sari chzn dkhta 
        return {"status": "success", "data": report}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/download-package", response_class=PlainTextResponse)
def download_package():
    summary = SESSION_CACHE.get("latest_summary", {})
    quiz = SESSION_CACHE.get("latest_quiz", {})
    
    if not summary and not quiz:
        return "No summary or quiz generated yet! Please upload a PPT and generate a quiz first."
    
    output = "========================================\n"
    output += " AI PPT SUMMARY & QUIZ PACKAGE EXPORT\n"
    output += "========================================\n\n"
    
    if summary:
        output += f"TITLE: {summary.get('title', 'N/A')}\n"
        output += f"OVERVIEW: {summary.get('overview', 'N/A')}\n\n"
        output += "--- TOPICS & KEY POINTS ---\n"
        for t in summary.get("topics", []):
            output += f"\nTopic: {t.get('topic_name')}\n"
            output += f"Definition: {t.get('definition')}\n"
            output += "Key Points:\n" + "".join([f" - {pt}\n" for pt in t.get("key_points", [])])
            output += f"Real World Example: {t.get('real_world_example')}\n"
            
    if quiz:
        output += "\n\n========================================\n"
        output += " QUIZ QUESTIONS & ANSWERS\n"
        output += "========================================\n"
        for q in quiz.get("questions", []):
            output += f"\nQ{q.get('id')} [{q.get('topic')}]: {q.get('question')}\n"
            if 'options' in q and q['options']:
                output += "Options:\n" + "".join([f"   - {opt}\n" for opt in q['options']])
                output += f"Correct Answer: {q.get('correct_answer')}\n"
            if 'ideal_answer' in q and q['ideal_answer']:
                output += f"Ideal Answer: {q.get('ideal_answer')}\n"
                
    return output

# ==========================================
# 4. EMBEDDED FRONTEND UI
# ==========================================
HTML_CONTENT = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>AI PPT Summarizer & Smart Quiz Engine</title>
    <script src="https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <style>
        * { box-sizing: border-box; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; margin: 0; padding: 0; }
        
        /* Dashboard Background: Ivory */
        body { 
            background: #faf8f2;
            color: #0f172a; 
            min-height: 100vh;
        }
        
        /* Header: Navy Blue */
        header { 
            background: #172554; 
            color: #faf8f2; 
            padding: 1.5rem 1.5rem; 
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 1rem;
            border-bottom: 3px solid #93c5fd; 
            box-shadow: 0 4px 14px rgba(23, 37, 84, 0.22);
        }
        
        .header-title {
            display: flex;
            align-items: center;
            gap: 12px;
        }
        
        .header-icon {
            width: 30px;
            height: 30px;
            fill: #faf8f2;
        }
        
        header h1 { font-size: 1.6rem; font-weight: 700; letter-spacing: 0.5px; color: #faf8f2; }

        .container { max-width: 900px; margin: 2rem auto; padding: 0 1rem; }
        
        /* Dashboard Cards */
        .card { 
            background: #ffffff; 
            border: 1px solid #e5dec9; 
            border-radius: 12px; 
            padding: 1.5rem; 
            margin-bottom: 1.5rem; 
            box-shadow: 0 6px 18px rgba(23, 37, 84, 0.07); 
            color: #0f172a; 
        }

        h2, h3, h4, label, strong, p, span, li { color: #0f172a !important; }
        
        .hidden { display: none !important; }
        .upload-box { display: flex; gap: 1rem; margin-top: 1rem; flex-wrap: wrap; align-items: center; }
        
        input[type="file"], input[type="number"], select, textarea { 
            background: #faf8f2; color: #0f172a; border: 1px solid #cbd5e1; border-radius: 6px; padding: 0.6rem; 
        }
        
        button { 
            background: #1e3a8a; 
            color: #faf8f2; 
            border: none; 
            padding: 0.75rem 1.5rem; 
            border-radius: 6px; 
            cursor: pointer; 
            font-weight: bold; 
            transition: all 0.2s ease-in-out;
        }
        button:hover { background: #172554; opacity: 0.95; }
        
        /* Process & Summarize button specific Navy Blue style matching header */
        .btn-process {
            background: #1e3a8a !important;
            color: #faf8f2 !important;
            border: 1px solid #172554;
        }
        .btn-process:hover {
            background: #172554 !important;
        }
        
        /* Download Button with ivory tone */
        .btn-download {
            background: #faf8f2;
            color: #172554 !important;
            border: 1px solid #cbd5e1;
        }
        .btn-download:hover {
            background: #e2e8f0;
        }
        
        .btn-secondary { background: #475569; color: #ffffff !important; }
        
        .overview-box { 
            background: #f3efe4; 
            color: #0f172a !important; 
            padding: 1rem; 
            border-left: 5px solid #1e3a8a; 
            margin: 1rem 0; 
            border-radius: 6px; 
        }
        
        .topic-card { 
            border: 1px solid #e5dec9; 
            padding: 1.2rem; 
            margin-top: 1rem; 
            border-radius: 8px; 
            background: #ffffff; 
            color: #0f172a; 
            box-shadow: 0 2px 8px rgba(23, 37, 84, 0.04);
        }

        /* Quiz Answer Feedback Styles */
        .q-correct-card {
            background: #f0fdf4 !important;
            border: 2px solid #16a34a !important;
        }
        .q-incorrect-card {
            background: #fef2f2 !important;
            border: 2px solid #dc2626 !important;
        }
        .feedback-correct {
            margin-top: 10px;
            padding: 10px 12px;
            background: #dcfce7;
            border-left: 4px solid #16a34a;
            border-radius: 6px;
            color: #166534 !important;
            font-weight: 600;
        }
        .feedback-incorrect {  /* class feedback-incorrect */
            margin-top: 10px;
            padding: 10px 12px;
            background: #fee2e2;  /*light red */
            border-left: 4px solid #dc2626; /*red line*/
            border-radius: 6px;
            color: #991b1b !important;   /*dark red, priority*/
            font-weight: 600;
        }
        .correct-ans-text {
            margin-top: 6px;
            padding: 8px 12px;
            background: #dcfce7;   /*light green */
            border: 1px solid #86efac;  /*thin green border on all sides.*/
            border-radius: 6px;
            color: #166534 !important;      /*dark green.*/
            font-weight: 700;
        }
        
        .definition-box { /*kisi topic ki def ko blue */
            background: #eff6ff; /*light blue*/
            color: #1e3a8a !important;          /*text dark blue.*/
            padding: 0.8rem; /*font size ka acc calculate karta (12.8px)*/
            margin: 0.5rem 0; /*8px*/
            border-left: 4px solid #1d4ed8;     /*blue line*/
            font-size: 0.95rem; /*rem relative unit()*/
            border-radius: 4px; 
        }
        
        .example-box { 
            background: #fef9c3; /*light yellow*/
            color: #854d0e !important; /*text color dark brown*/
            padding: 0.8rem; 
            margin-top: 0.5rem; 
            border-left: 4px solid #ca8a04;   /*yellow/brown line*/
            font-style: italic; 
            border-radius: 4px; 
        }
        
        /* Mermaid Diagram Container */
        .mermaid {
            background: #ffffff;        /*white*/
            padding: 20px;
            border-radius: 8px;
            margin-top: 15px;
            border: 2px solid #1e3a8a;      /*dark blue*/
            text-align: center;
            overflow-x: auto; /*if diagram is width is large then it allows horizontal scrolling*/
        }
        .mermaid svg {  /*mermaid is library , used to make flow / diagram */
            max-width: 100%;
            height: auto;       /* diagram height automatically adjust huti h*/
        }
        .mermaid .node rect, .mermaid .node circle, .mermaid .node ellipse, .mermaid .node polygon, .mermaid .node path {/*path which for connecting lines which is draaw*/
            fill: #ffffff !important;
            stroke: #1e3a8a !important;     /*dark blue, stroke use for shape boundry or outline*/
            stroke-width: 2px !important;
        }
        .mermaid .node text, .mermaid span, .mermaid tspan { /*tspan text part */
            fill: #0f172a !important;       /*Very Dark Navy Blue (almost black)*/
            color: #0f172a !important;
            font-weight: 600 !important;
        }
        .mermaid .edgePath .path {/*to connect notes in diagram*/
            stroke: #1e3a8a !important;
            stroke-width: 2px !important;
        }

/* Styles the full-screen quiz settings modal */
        .modal { position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(15,23,42,0.7)/* Dark transparent background */; display: flex; align-items: center; justify-content: center; }

        /* Styles the quiz settings box inside the modal */
        .modal-content { background: #ffffff; border: 1px solid #cbd5e1 /* Light gray border */; color: #0f172a /* Very dark navy text */; padding: 2rem; border-radius: 10px; width: 400px; text-align: left; }

        /* Styles dropdown and input fields inside the modal-content box */
        .modal-content select, .modal-content input { width: 100%; padding: 0.5rem; margin: 0.5rem 0 1rem 0; }

/* Arranges analytics content in a grid layout */
        .analytics-grid { display: grid /* Enables CSS Grid */; grid-template-columns: 1fr 1fr /* Creates two equal columns */; gap: 1rem; margin-top: 1rem; }

        /*This CSS styles the loading message that appears while the PowerPoint is being processed.*/
        #loading { margin-top: 10px; color: #1e3a8a /* Sets dark blue text color */; font-weight: bold; }
        /* Adjusts the analytics layout for screens up to 600px wide */
        @media (max-width: 600px) { .analytics-grid { grid-template-columns: 1fr ; } }
    </style>
</head>
<body>
    <header>
        <div class="header-title">
            <svg class="header-icon" viewBox="0 0 24 24">
                <path d="M12 3L1 9l11 6 9-4.91V17h2V9L12 3z M5 13.18v4L12 21l7-3.82v-4L12 17l-7-3.82z"/>
            </svg>
            <h1>AI PPT Summarizer & Smart Quiz Engine</h1>
        </div>
        <button class="btn-download" onclick="downloadPackage()">📥 Download Summary & Quiz</button>
    </header>

    <main class="container">
        <section id="upload-section" class="card">
            <h2>1. Upload PowerPoint Presentation (.pptx)</h2>
            <div class="upload-box" style="flex-direction: column; align-items: stretch;">
                <div style="display: flex; gap: 1rem; flex-wrap: wrap;">
                    <input type="file" id="pptFile" accept=".pptx" style="flex: 2;">
                    <select id="summaryLanguage" style="flex: 1;">
                        <option value="english">English</option>
                        <option value="roman_english">Roman English</option>
                    </select>
                </div>
                <div style="margin-top: 10px;">
                    <button class="btn-process" onclick="uploadPPT()">Process & Summarize PPT</button>
                </div>
            </div>
            <div id="loading" class="hidden">🔄 Processing PPT with Groq... Please wait.</div>
        </section>

        <section id="summary-section" class="card hidden">
            <h2 id="summary-title">PPT Summary</h2>
            <p id="summary-overview" class="overview-box"></p>
            <div id="topics-container"></div>
            <div class="action-bar" style="margin-top:20px;">
                <button class="btn-primary" onclick="showQuizModal()">Go to Take Quiz 📝</button>
            </div>
        </section>

        <div id="quiz-modal" class="modal hidden">
            <div class="modal-content">
                <h3>Configure Your Quiz</h3>
                
                <label><strong>Quiz Type:</strong></label>
                <select id="quizTypeSelect">
                    <option value="mix">Mix (MCQs, True/False, Short Q&A)</option>
                    <option value="mcq">Multiple Choice Questions (MCQs)</option>
                    <option value="short_answer">Short Question Answers</option>
                    <option value="true_false">True / False</option>
                </select>

                <label><strong>Difficulty Level:</strong></label>
                <select id="quizDifficultySelect">
                    <option value="Medium">Medium</option>
                    <option value="Easy">Easy</option>
                    <option value="High">High (Hard)</option>
                </select>

                <label><strong>Number of Questions (Limit):</strong></label>
                <input type="number" id="quizLimitInput" value="5" min="1" max="15">

                <div class="modal-buttons" style="display:flex; justify-content: space-between; margin-top: 1rem;">
                    <button onclick="startQuiz()">Start Quiz</button>
                    <button class="btn-secondary" onclick="closeQuizModal()">Cancel</button>
                </div>
            </div>
        </div>

        <section id="quiz-section" class="card hidden">
            <h2>Attempt Quiz</h2>
            <form id="quiz-form"></form>
            <button onclick="submitQuiz()" style="margin-top:15px;">Submit Quiz & View Analytics</button>
        </section>

        <section id="analytics-section" class="card hidden">
            <h2>📊 Performance & Weak Area Analytics</h2>
            <div class="analytics-grid">
                <div class="chart-box">
                    <canvas id="scoreChart"></canvas>
                </div>
                <div class="report-box">
                    <h3 id="overall-score">Preparedness: 0%</h3>
                    <p id="performance-summary" style="margin:10px 0; color: #0f172a;"></p>
                    <h4 style="color:#dc2626;">⚠️ Weak Areas Needing Focus:</h4>
                    <ul id="weak-areas-list" style="margin-left:20px; color:#991b1b;"></ul>
                    <h4 style="color:#1e3a8a; margin-top:10px;">🎯 Recommended Action Plan:</h4>
                    <ul id="action-plan-list" style="margin-left:20px; color:#172554;"></ul>
                </div>
            </div>
        </section>
    </main>

    <script>
        const API_URL = "/api";
        let currentQuizData = null;
        let scoreChartInstance = null;

        mermaid.initialize({ 
            startOnLoad: false, 
            theme: 'base',
            themeVariables: {
                background: '#ffffff',
                primaryColor: '#ffffff',
                primaryTextColor: '#0f172a',
                primaryBorderColor: '#1e3a8a',
                lineColor: '#1e3a8a',
                secondaryColor: '#faf8f2',
                tertiaryColor: '#f3efe4',
                fontSize: '16px',
                fontFamily: 'Segoe UI'
            }
        });

        async function uploadPPT() {
            const fileInput = document.getElementById('pptFile');
            const languageSelect = document.getElementById('summaryLanguage');
            
            if (!fileInput.files[0]) return alert('Please select a PPTX file!');

            const formData = new FormData();
            formData.append('file', fileInput.files[0]);
            formData.append('language', languageSelect.value);

            document.getElementById('loading').classList.remove('hidden');

            try {
                const response = await fetch(`${API_URL}/upload-ppt`, {
                    method: 'POST',
                    body: formData
                });
                const result = await response.json();
                
                if (result.status === 'success') {
                    displaySummary(result.data);
                } else {
                    alert('Error: ' + (result.detail || 'Upload failed'));
                }
            } catch (err) {
                alert('Failed to connect to backend server!');
            } finally {
                document.getElementById('loading').classList.add('hidden');
            }
        }

        function displaySummary(data) {
            document.getElementById('summary-title').innerText = data.title || "PPT Summary";
            document.getElementById('summary-overview').innerText = data.overview;

            const container = document.getElementById('topics-container');
            container.innerHTML = '';

            data.topics.forEach((topic, index) => {
                const topicEl = document.createElement('div');
                topicEl.className = 'topic-card';
                
                let pointsHtml = topic.key_points.map(pt => `<li>${pt}</li>`).join('');
                let diagramHtml = topic.mermaid_diagram 
                    ? `<div class="mermaid" id="diagram-${index}">${topic.mermaid_diagram}</div>` 
                    : '';

                topicEl.innerHTML = `
                    <h3>📌 ${topic.topic_name}</h3>
                    <div class="definition-box"><strong>Definition:</strong> ${topic.definition}</div>
                    <ul style="margin-left:20px; margin-top:5px; color:#0f172a;">${pointsHtml}</ul>
                    <div class="example-box"><strong>Real World Example:</strong> ${topic.real_world_example}</div>
                    ${diagramHtml}
                `;
                container.appendChild(topicEl);
            });

            document.getElementById('summary-section').classList.remove('hidden');
            
            setTimeout(() => {
                mermaid.run().then(() => {
                    document.querySelectorAll('.mermaid svg text, .mermaid svg tspan').forEach(el => {
                        el.style.fill = '#0f172a';
                        el.style.color = '#0f172a';
                        el.setAttribute('fill', '#0f172a');
                    });
                });
            }, 300);
        }

        function downloadPackage() {
            window.location.href = `${API_URL}/download-package`;
        }

        function showQuizModal() { document.getElementById('quiz-modal').classList.remove('hidden'); }
        function closeQuizModal() { document.getElementById('quiz-modal').classList.add('hidden'); }

        async function startQuiz() {
            const quizType = document.getElementById('quizTypeSelect').value;
            const difficulty = document.getElementById('quizDifficultySelect').value;
            const limit = document.getElementById('quizLimitInput').value;
            closeQuizModal();

            const formData = new FormData();
            formData.append('quiz_type', quizType);
            formData.append('difficulty', difficulty);
            formData.append('limit', limit);

            try {
                const res = await fetch(`${API_URL}/generate-quiz`, { method: 'POST', body: formData });
                const result = await res.json();
                
                if (result.status === 'success') {
                    currentQuizData = result.data;
                    renderQuiz(result.data);
                } else {
                    alert('Quiz generation error: ' + result.detail);
                }
            } catch (e) {
                alert('Quiz generation failed!');
            }
        }

        function renderQuiz(quiz) {
            const form = document.getElementById('quiz-form');
            form.innerHTML = '';

            quiz.questions.forEach((q, idx) => {
                const div = document.createElement('div');
                div.className = 'topic-card';
                div.id = `quiz-q-${q.id}`;
                
                let inputHtml = '';
                if (q.type === 'mcq' || q.type === 'true_false') {
                    inputHtml = q.options.map(opt => `
                        <label style="display:block; margin-top:6px; cursor:pointer; color:#0f172a;"><input type="radio" name="q_${q.id}" value="${opt}"> ${opt}</label>
                    `).join('');
                } else {
                    inputHtml = `<textarea name="q_${q.id}" rows="3" style="width:100%; margin-top:8px; padding:8px; background:#faf8f2; color:#0f172a; border:1px solid #cbd5e1; border-radius:5px;" placeholder="Type your answer here..."></textarea>`;
                }

                div.innerHTML = `<h4 style="color:#0f172a;">Q${idx+1} [${q.topic}]: ${q.question}</h4>${inputHtml}<div id="feedback-${q.id}"></div>`;
                form.appendChild(div);
            });

            document.getElementById('quiz-section').classList.remove('hidden');
        }

        async function submitQuiz() {
            const submissions = [];

            currentQuizData.questions.forEach(q => {
                let answer = "";
                if (q.type === 'mcq' || q.type === 'true_false') {
                    const selected = document.querySelector(`input[name="q_${q.id}"]:checked`);
                    answer = selected ? selected.value : "Not Answered";
                } else {
                    const txt = document.querySelector(`textarea[name="q_${q.id}"]`);
                    answer = txt ? txt.value : "Not Answered";
                }

                submissions.push({
                    question_id: q.id,
                    topic: q.topic,
                    question: q.question,
                    user_answer: answer
                });

                const cardEl = document.getElementById(`quiz-q-${q.id}`);
                const feedbackEl = document.getElementById(`feedback-${q.id}`);

                if (cardEl && feedbackEl) {
                    cardEl.classList.remove('q-correct-card', 'q-incorrect-card');

                    if ((q.type === 'mcq' || q.type === 'true_false') && q.correct_answer) {
                        const isCorrect = answer.trim().toLowerCase() === q.correct_answer.trim().toLowerCase();
                        if (isCorrect) {
                            cardEl.classList.add('q-correct-card');
                            feedbackEl.innerHTML = `<div class="feedback-correct">✅ Correct! Your answer: ${answer}</div>`;
                        } else {
                            cardEl.classList.add('q-incorrect-card');
                            feedbackEl.innerHTML = `
                                <div class="feedback-incorrect">❌ Incorrect! Your answer: ${answer || "Not Answered"}</div>
                                <div class="correct-ans-text">✔ Correct Answer: ${q.correct_answer}</div>
                            `;
                        }
                    } else if (q.ideal_answer) {
                        feedbackEl.innerHTML = `<div class="correct-ans-text">💡 Ideal Answer: ${q.ideal_answer}</div>`;
                    }
                }
            });

            try {
                const res = await fetch(`${API_URL}/evaluate-quiz`, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ submissions: submissions })
                });
                const result = await res.json();

                if (result.status === 'success') {
                    displayAnalytics(result.data);
                }
            } catch (e) {
                alert('Evaluation failed!');
            }
        }

        function displayAnalytics(report) {
            document.getElementById('analytics-section').classList.remove('hidden');

            const rawScore = parseFloat(report.overall_score_percentage);
            const preparedScore = Number.isNaN(rawScore) ? 0 : Math.max(0, Math.min(100, rawScore));
            const gapScore = Number((100 - preparedScore).toFixed(1));

            document.getElementById('overall-score').innerText = `Preparedness: ${preparedScore}%`;
            document.getElementById('performance-summary').innerText = report.performance_summary;

            const weakList = document.getElementById('weak-areas-list');
            weakList.innerHTML = report.weak_areas_to_focus.map(w => `<li>${w}</li>`).join('');

            const actionList = document.getElementById('action-plan-list');
            actionList.innerHTML = report.recommended_action_plan.map(a => `<li>${a}</li>`).join('');

            if (scoreChartInstance) {
                scoreChartInstance.destroy();
            }

            const ctx = document.getElementById('scoreChart').getContext('2d');
            scoreChartInstance = new Chart(ctx, {
                type: 'doughnut',
                data: {
                    labels: ['Prepared Score %', 'Gap %'],
                    datasets: [{
                        data: [preparedScore, gapScore],
                        backgroundColor: ['#16a34a', '#dc2626']
                    }]
                },
                options: {
                    plugins: {
                        legend: { labels: { color: '#0f172a' } }
                    }
                }
            });
        }
    </script>
</body>
</html>
"""

@app.get("/", response_class=HTMLResponse)
def serve_ui():
    return HTML_CONTENT

if __name__ == "__main__":
    uvicorn.run(app, host="127.0.0.1", port=8500)