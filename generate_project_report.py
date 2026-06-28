from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

doc = Document()

def add_heading(text, level=1):
    doc.add_heading(text, level=level)

def add_paragraph(text, bold=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    return p

def add_bullet(text):
    p = doc.add_paragraph(text, style='List Bullet')
    return p

def add_number(text):
    p = doc.add_paragraph(text, style='List Number')
    return p

def add_section(title, content_lines):
    add_heading(title, level=2)
    for line in content_lines:
        if isinstance(line, str):
            add_paragraph(line)
        elif isinstance(line, tuple) and line[0] == 'bullet':
            add_bullet(line[1])
        elif isinstance(line, tuple) and line[0] == 'number':
            add_number(line[1])

# Title page
p = doc.add_paragraph()
r = p.add_run('Enterprise Chatbot for IOCL Paradeep Refinery')
r.bold = True
r.font.size = Pt(24)
p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_paragraph()
doc.add_paragraph()
p2 = doc.add_paragraph()
r2 = p2.add_run('Final Year B.Tech Project Report')
r2.bold = True
r2.font.size = Pt(18)
p2.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_paragraph()
doc.add_paragraph()
p3 = doc.add_paragraph()
r3 = p3.add_run('Submitted To: Indian Oil Corporation Limited (IOCL), Paradeep Refinery')
r3.font.size = Pt(14)
p3.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_paragraph()
p4 = doc.add_paragraph()
r4 = p4.add_run('Project Name: Enterprise Chatbot')
r4.font.size = Pt(14)
p4.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_paragraph()
p5 = doc.add_paragraph()
r5 = p5.add_run('Author: [Your Name]')
r5.font.size = Pt(14)
p5.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_page_break()

# Document content
add_heading('Project Report', level=1)
add_heading('1. Introduction', level=2)
add_paragraph('This final year B.Tech project develops an AI-powered enterprise chatbot application designed for document-driven question answering and intelligent retrieval. The system allows users to upload documents, ask questions in text or voice, and receive concise answers supported directly by the uploaded content.')

add_heading('2. Project Objectives', level=2)
add_paragraph('The main objectives of this project are:')
add_bullet('Build a secure web-based interface for users to upload documents and ask questions.')
add_bullet('Implement a retrieval-augmented generation (RAG) pipeline to provide grounded answers from documents.')
add_bullet('Support multiple document formats including PDF, DOCX, XLSX, and TXT.')
add_bullet('Provide authentication, session history, and conversational memory features.')
add_bullet('Include voice transcription and text-to-speech capabilities for a richer user experience.')

add_heading('3. Scope and Use Case', level=2)
add_paragraph('This chatbot is intended to support enterprise users at IOCL Paradeep Refinery by enabling fast access to information stored in refinery documents. The system helps employees, engineers, and inspectors quickly search policies, manuals, specifications, and operational documents using natural language.')

add_heading('4. System Overview', level=2)
add_paragraph('The project is a two-tier web application with a React frontend and a FastAPI backend. The backend performs document ingestion, vector embedding, retrieval, reranking, and answer generation using modern AI models. The frontend manages user interactions, authentication, document upload, chat sessions, and history browsing.')

add_heading('5. Technology Stack', level=2)
add_paragraph('The application uses the following technologies:')
add_bullet('Frontend: React, Vite, Axios, React Router, React Dropzone, React Icons')
add_bullet('Backend: Python, FastAPI, SQLAlchemy, UVicorn, pydantic')
add_bullet('AI / NLP: RAG pipeline, Hugging Face embeddings, CrossEncoder reranker, Groq LLaMA model')
add_bullet('Speech: OpenAI Whisper for transcription, gTTS for text-to-speech')
add_bullet('Data Storage: SQLite database and FAISS vector store')
add_bullet('Security: JWT-based authentication and bcrypt password hashing')

add_heading('6. Architecture and Data Flow', level=2)
add_paragraph('The application architecture consists of the following major components: backend, frontend, vector store, chat history, and audio pipeline. The data flow is described below:')
add_number('User logs in or registers using a secure authentication form.')
add_number('Authenticated users upload documents in supported formats to the backend.')
add_number('The backend extracts text, chunks documents, computes vector embeddings, and stores them in FAISS.')
add_number('The user submits a question through chat. The backend performs retrieval, reranking, prompt construction, and answer generation via an LLM.')
add_number('The answer is returned to the frontend, displayed with source references, and optionally spoken aloud.')
add_number('Conversation history and session metadata are stored in SQLite for later review.')

add_heading('7. Backend Design', level=2)
add_paragraph('The backend is implemented in Python using FastAPI and modular code. Key backend modules include:')
add_bullet('main.py: Defines API endpoints for upload, question answering, voice transcription, authentication, and status.')
add_bullet('rag.py: Implements document loading, chunking, embedding, retrieval, reranking, prompt assembly, and answer verification.')
add_bullet('auth.py: Provides secure password hashing, JWT generation, and authentication dependencies.')
add_bullet('database.py: Defines SQLAlchemy models for users, chat sessions, and messages and initializes the SQLite database.')
add_bullet('voice.py: Handles audio transcription with Whisper and text-to-speech with gTTS.')
add_bullet('routers/auth_router.py: Routes for login, registration, and user profile retrieval.')
add_bullet('routers/history_router.py: Routes for session creation, message saving, history retrieval, and session management.')

add_heading('8. Retrieval-Augmented Generation Pipeline', level=2)
add_paragraph('The RAG pipeline combines document retrieval with language model generation. The process includes:')
add_bullet('Document loading from PDF, DOCX, XLSX, and TXT formats.')
add_bullet('Text extraction and chunking into overlapping segments for better retrieval accuracy.')
add_bullet('Embedding generation using a Hugging Face embedding model to represent document chunks as vectors.')
add_bullet('Vector storage in FAISS for efficient semantic similarity search.')
add_bullet('Query expansion to create multiple paraphrases of the user question and improve recall.')
add_bullet('Reranking using a CrossEncoder model to select the most relevant chunks for answer generation.')
add_bullet('Prompt construction with strict system instructions to ensure the LLM answers only from provided context.')
add_bullet('Answer verification by checking the output against context and rejecting unsupported answers.')

add_heading('9. Document Processing and Supported File Types', level=2)
add_paragraph('The system supports four primary document formats:')
add_bullet('PDF files using PyMuPDF (fitz) to extract page text.')
add_bullet('DOCX files using python-docx to parse paragraphs.')
add_bullet('XLSX files using openpyxl to read each sheet and convert rows into text lines.')
add_bullet('Plain text files with UTF-8 decoding.')

add_heading('10. User Interface and Frontend Design', level=2)
add_paragraph('The frontend is built using React and Vite, with a clean and responsive layout. Main user interfaces include:')
add_bullet('Login page for secure access.')
add_bullet('Registration page with validation for username, email, and password confirmation.')
add_bullet('Chat page where users upload documents, ask questions, and receive answers.')
add_bullet('History page where users can browse saved chat sessions, load old conversations, and delete sessions.')

add_heading('11. Security and Authentication', level=2)
add_paragraph('Security considerations implemented in the project include:')
add_bullet('User credentials are stored as bcrypt-hashed passwords.')
add_bullet('JWT tokens secure API access and protect endpoints.')
add_bullet('Protected routes use dependency injection to verify token validity before responding.')
add_bullet('Session management ensures only the authenticated user can access their chat history.')

add_heading('12. Chat History and Session Management', level=2)
add_paragraph('The application records conversation history in SQLite. Each session stores:')
add_bullet('A session title and timestamp metadata.')
add_bullet('Associated document list for the chat session.')
add_bullet('User and assistant messages with source references when available.')
add_bullet('APIs to retrieve sessions, fetch messages, delete sessions, and update session titles.')

add_heading('13. Voice Input and Output', level=2)
add_paragraph('This project includes voice capabilities to enhance accessibility:')
add_bullet('Speech-to-text using OpenAI Whisper for audio transcription.')
add_bullet('Text-to-speech using gTTS to play audio responses back to the user.')
add_bullet('Supported audio formats include WAV, MP3, M4A, OGG, and WEBM.')

add_heading('14. Deployment and Setup', level=2)
add_paragraph('The application can be run locally with the following setup:')
add_number('Install Python 3.10 or newer and Node.js 18 or newer.')
add_number('Install backend dependencies in a Python virtual environment.')
add_number('Create a .env file in the backend folder with the GROQ_API_KEY environment variable.')
add_number('Start the backend with Uvicorn on port 8000.')
add_number('Install frontend dependencies with npm and start the Vite development server.')
add_paragraph('The frontend communicates with the backend via HTTP requests to localhost:8000. Authentication tokens are stored securely in browser local storage and automatically added to each API request.')

add_heading('15. Project Files and Structure', level=2)
add_paragraph('The repository is organized into backend and frontend directories, with the following major files:')
add_bullet('backend/main.py: API server and endpoint definitions.')
add_bullet('backend/rag.py: Core retrieval-augmented generation pipeline implementation.')
add_bullet('backend/auth.py: Authentication utilities and JWT logic.')
add_bullet('backend/database.py: Database models and table creation.')
add_bullet('backend/voice.py: Speech transcription and text-to-speech functions.')
add_bullet('backend/routers/auth_router.py: Authentication endpoints.')
add_bullet('backend/routers/history_router.py: Chat history endpoints.')
add_bullet('frontend/src/App.jsx: Main application router and authentication state.')
add_bullet('frontend/src/pages/Login.jsx, Register.jsx, Chat.jsx, History.jsx: User-facing pages.')
add_bullet('frontend/src/components/Sidebar.jsx, ChatArea.jsx, Message.jsx: Reusable UI components.')
add_bullet('frontend/src/api.js: Axios configuration with JWT interceptor.')

add_heading('16. Benefits and Impact', level=2)
add_paragraph('This solution adds value to IOCL Paradeep Refinery by reducing the time required to find information within operational documents. It offers:')
add_bullet('Faster access to technical and procedural knowledge from multiple document formats.')
add_bullet('Reduced manual search effort for refinery staff and inspectors.')
add_bullet('A secure, role-based interface for enterprise document inquiry.')
add_bullet('Adaptive support for both text and voice interactions.')

add_heading('17. Challenges and Future Enhancements', level=2)
add_paragraph('Potential challenges and improvements include:')
add_bullet('Expanding support for additional file formats such as PPTX and HTML.')
add_bullet('Enhancing the LLM answer verification process for larger document collections.')
add_bullet('Adding role-based access control and audit logging for enterprise compliance.')
add_bullet('Deploying to a production server with HTTPS, load balancing, and containerization.')

add_heading('18. Conclusion', level=2)
add_paragraph('The Enterprise Chatbot project demonstrates a complete end-to-end solution for intelligent document question answering. It combines modern AI retrieval and generation techniques with practical enterprise features such as secure authentication, session history, and voice interaction. The system is well-suited for deployment in a refinery environment where quick access to documentary knowledge is essential.')

add_heading('19. References', level=2)
add_paragraph('Project references include:')
add_bullet('FastAPI documentation for backend API development.')
add_bullet('React and Vite documentation for frontend application development.')
add_bullet('FAISS documentation for vector search and retrieval.')
add_bullet('OpenAI Whisper and gTTS for audio processing capabilities.')

filename = 'Enterprise_Chatbot_Project_Report.docx'
doc.save(filename)
print(filename)
