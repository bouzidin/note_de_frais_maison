from groq import Groq

from dotenv import load_dotenv
import os 

load_dotenv()


def read_file(file_path):
    with open(file_path, "r") as file:
        return file.read()


def ask_llm(user_interaction):
    client = Groq(api_key=os.environ["GROQ_KEY"])

    chat_completion = client.chat.completions.create(
        messages=[
            {
                "role": "system",
                "content": read_file(file_path="./prompts_system/llm.txt")            
            },

            {
                "role": "user",
                "content": user_interaction,
            }
        ],
        model="openai/gpt-oss-120b"
    )

    llm_response = chat_completion.choices[0].message.content

    return llm_response



response = ask_llm(user_interaction="quel est nombre de nombres premiers entre 0 et 100 ?")
print(response)