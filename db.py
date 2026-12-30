from langchain_community.vectorstores import Chroma
from langchain.chat_models import init_chat_model
from langchain_huggingface.embeddings import HuggingFaceEmbeddings
from langchain_text_splitters import RecursiveCharacterTextSplitter
from dotenv import load_dotenv
from langchain_community.document_loaders import PyPDFLoader

data=PyPDFLoader("Derm_Handbook_3rd-Edition-_Nov_2020-FINAL.pdf")
doc=data.load()


splitter=RecursiveCharacterTextSplitter(
    chunk_size =1000,
    chunk_overlap=200
)

chunk=splitter.split_documents(doc)

embedding_model=HuggingFaceEmbeddings(model_name="sentence-transformers/all-MiniLM-L6-v2")

vector=Chroma.from_documents(
    documents=chunk,
    embedding=embedding_model,
    persist_directory="chroma_db"
)

print("done")