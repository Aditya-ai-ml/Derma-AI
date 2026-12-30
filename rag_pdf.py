from dotenv import load_dotenv
from langchain_community.document_loaders import PyPDFLoader
from langchain.chat_models import init_chat_model
from langchain_core.messages import SystemMessage,AIMessage,HumanMessage
from langchain_community.vectorstores import Chroma
from langchain_core.prompts import ChatPromptTemplate
from langchain_community.embeddings import HuggingFaceEmbeddings
from langchain_core.runnables import (
    RunnableLambda,
    RunnablePassthrough
)
load_dotenv()

embedding_model=HuggingFaceEmbeddings(model_name="sentence-transformers/all-MiniLM-L6-v2")

vectorstore=Chroma(
    persist_directory="chroma_db",
    embedding_function=embedding_model
)

retriver=vectorstore.as_retriever(
    search_type="mmr",
    search_kwargs={
        "k":4,
        "fetch_k":10,
        "lambda_mult":0.5
    }
)
llm=init_chat_model(
    "openai/gpt-oss-20b",
    model_provider="groq"
)

prompt=ChatPromptTemplate.from_messages(
    [
        (
            "system",
            """You are a helpful AI assistant.

Use only the provided context to answer the question.
Do not use outside knowledge.

If the answer is not present in the context,
say exactly:
"I could not find the answer in the given document."
"""
        ),
        (
            "human",
            """Context:
{context}

Question:
{question}
"""
        )
    ]
)


def format_docs(docs):
    return "\n\n".join(
        doc.page_content for doc in docs
    )


# ============================================================
# 7. BUILD RAG CHAIN USING LCEL
# ============================================================

rag_chain = (
    {
        "context": retriver |  RunnableLambda(format_docs),
        "question": RunnablePassthrough()
    }
    | prompt
    | llm
)



print("--------- RAG System Initialized ---------")
print("Enter 0 to exit.")

while True:
    query = input("\nEnter your query: ").strip()

    if query == "0":
        break

    if not query:
        continue

    response = rag_chain.invoke(query)

    print(f"\nAI: {response.content}")


print("RAG System Closed.")
