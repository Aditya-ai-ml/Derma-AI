# Derma AI – Intelligent Skin Insights

Derma AI is an AI-powered skin analysis application that combines deep learning and Generative AI to provide preliminary skin image analysis and interactive follow-up questions.

The application uses a fine-tuned ResNet18 model to identify possible skin conditions and a Groq-powered LLM to ask relevant questions and refine the initial predictions.

> **Disclaimer:** This project is an educational prototype, not a medical device. Its predictions are not medical diagnoses. Always consult a qualified healthcare professional.

## Features

- Skin image analysis using a fine-tuned ResNet18 model.
- Top-3 predicted skin disease classes.
- AI-generated follow-up questions using Groq.
- Refined predictions based on user responses.
- PDF report generation.
- Dermatology PDF document analysis using RAG.
- Streamlit-based interactive interface.

## Tech Stack

- Python
- Streamlit
- PyTorch
- ResNet18
- LangChain
- Groq API
- ChromaDB
- Hugging Face Sentence Transformers

## Project Structure

```text
Derma-AI/
│
├── app.py
├── predict.py
├── llm.py
├── rag_pdf.py
├── db.py
├── requirements.txt
├── .env.example
├── .gitignore
├── best_resnet18_finetuned_skin_disease.pth
├── derma_ai_logo.png
├── README.md
│
└── notebook/
    └── day1_setup.ipynb
```

## Installation and Setup

### 1. Clone the repository

```bash
git clone https://github.com/Aditya-ai-ml/Derma-AI.git
cd Derma-AI
```

### 2. Create a virtual environment

```bash
python -m venv .venv
```

Activate it:

**Windows PowerShell:**

```powershell
.venv\Scripts\Activate.ps1
```

**Windows Command Prompt:**

```cmd
.venv\Scripts\activate.bat
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Configure environment variables

Create a `.env` file in the project root directory.

Use `.env.example` as a reference and add your own Groq API key.

```env
GROQ_API_KEY=your_groq_api_key
```

Never upload your actual `.env` file or API key to GitHub.

### 5. Run the application

```bash
streamlit run app.py
```

The application should open in your browser.

## Model Information

Derma AI uses a fine-tuned ResNet18 model stored in:

```text
best_resnet18_finetuned_skin_disease.pth
```

Keep this model file in the project root directory. The application requires this checkpoint for image prediction.

## RAG Document Analysis

The project also includes a PDF-based document analysis module using:

- ChromaDB for vector storage.
- Hugging Face sentence-transformer embeddings.
- LangChain for document retrieval and processing.

Provide your own dermatology PDF documents where required. Do not redistribute copyrighted documents without permission.

## Important Notes

- A valid Groq API key is required for LLM-powered features.
- Model predictions may be inaccurate.
- The notebook may require a separately configured training dataset.
- The application is intended for educational and research purposes only.

## Author

**Aditya Bhatt**

GitHub: [Aditya-ai-ml](https://github.com/Aditya-ai-ml)