from pptx import Presentation
import json
from g4f.client import Client

def read_and_generate(file_path):
    prs = Presentation(file_path)

    text_runs = ""

    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    text_runs += run.text
    return generate(text_runs)


def generate(text):
    client = Client()
    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[{"role": "user", "content": f"create simple questions for grade 1 and simple one word answers in json format about this topic: {text}"}],
        web_search=False
    )
    return json.loads(str(response.choices[0].message.content).split("```")[1].replace("json", ""))



def compare_answers(question, correct_answer, given_answer_by_user):
    client = Client()
    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[{"role": "user", "content": f"can you determine how close is the answer is by percentage only based on these context and dont ask further questions: question: {question} The correct answer is {correct_answer} , Answer given by user is:{given_answer_by_user}"}],
        web_search=False
    )
    return response.choices[0].message.content
    

if __name__ == "__main__":        
    result = read_and_generate('ppts/IS101-Week-8 (1).pptx')
    print(result)