from groq import Groq

from dotenv import load_dotenv
import os 

import json

load_dotenv()

import base64

def read_file(file_path):
    with open(file_path, "r") as file:
        return file.read()


def encode_image(image_path):
  with open(image_path, "rb") as image_file:
    return base64.b64encode(image_file.read()).decode('utf-8')


def extract_information_from_invoice(image_path):
    base64_image = encode_image(image_path)

    client = Groq(api_key=os.environ.get("GROQ_KEY"))

    chat_completion = client.chat.completions.create(
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": read_file(file_path="./prompts_system/note_de_frais.txt") },
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/jpeg;base64,{base64_image}",
                        },
                    },
                ],
            }
        ],
        model="qwen/qwen3.8-27b",
        response_format={"type": "json_object"},
        temperature=0
    )

    invoice_information = json.loads(chat_completion.choices[0].message.content)
    
    return invoice_information


image_path = "./exemple_facture.jpg"
invoice_information = extract_information_from_invoice(image_path)


print(invoice_information)