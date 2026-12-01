from groq import Groq

from dotenv import load_dotenv
import os 

load_dotenv()

import base64

def read_file(file_path):
    with open(file_path, "r") as file:
        return file.read()

    
# Function to encode the image
def encode_image(image_path):
  with open(image_path, "rb") as image_file:
    return base64.b64encode(image_file.read()).decode('utf-8')

# Path to your image
image_path = "C:\\Users\\nbouzidi\\Desktop\\Formation_python\\exemple-ticket-caisse-restaurant.jpg"

# Getting the base64 string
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
)

print(chat_completion.choices[0].message.content)