from dotenv import load_dotenv
from langchain_core.prompts import ChatPromptTemplate
from langchain.chat_models import init_chat_model
from langchain_core.output_parsers import StrOutputParser

load_dotenv()

model=init_chat_model(
    "openai/gpt-oss-20b",
    model_provider="groq"
)

question_template=ChatPromptTemplate.from_messages([
    ("system", 
     "You are an expert clinical diagnostic assistant. "
     "Given the top 3 skin disease predictions from a vision model, generate exactly 5 to 6 targeted, "
     "high-yield diagnostic questions to differentiate between these conditions. "
     "For each question, provide 3 to 4 clear multiple-choice options. "
     "Format your response clearly as plain text with numbered questions and bulleted options."
    ),

    ("human","here are the top 3 predictions:\n {prediction}")
])
question=question_template|model

refine_template=ChatPromptTemplate.from_messages([
    ("system", 
     "You are an expert clinical assistant. "
     "Based on the initial computer vision predictions and the user's answers to the diagnostic multiple-choice questions, "
     "re-evaluate the conditions. Provide a revised top 3 list with updated confidence percentages "
     "and a short clinical reason explaining how the answers changed the ranking."
    ),
    ("human", "Initial Predictions:\n{predictions}\n\nUser's Selected Answers:\n{answers}")
])

refine=refine_template|model



def get_question(prediction_list):
    predict=(
        f"1.{prediction_list[0]['disease']} ({prediction_list[0]['confidence']:.1f}%)\n"
        f"2.{prediction_list[1]['disease']} ({prediction_list[1]['confidence']:.1f}%)\n"
        f"3.{prediction_list[2]['disease']} ({prediction_list[2]['confidence']:.1f}%)\n"
    )

   
    respose=question.invoke({"prediction":predict})
    return respose.content 


def refine_predict(prediction_list,summary_answers):
    predict=(
        f"1.{prediction_list[0]['disease']}\n"
        f"2.{prediction_list[1]['disease']}\n"
        f"3.{prediction_list[2]['disease']}\n"
    )
   
   
    response=refine.invoke({
        "predictions":predict,
        "answers":summary_answers
    })

    return response.content