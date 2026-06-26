import os
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from tqdm import tqdm
import time
import random
import re

# 1 Configure Gemini Pro API
genai.configure(api_key="AIzaSyBAfHxkp5ngUakNyPDHkCkyHsLx21SGQnY") #PARTHU
#AIzaSyDVVXljHeC0PSZdg0oAEMqnDSHD_EPtkmA #New Parthu
#AIzaSyBeeaqCuUiYn2_SmbSOkwVOk25zZkhKnXQ
#AIzaSyBn91Nje19UAtiLjhHE1K7rSh5SuneTIN4
#AIzaSyAi6t8xHaZebMZ4cRgxvca4PaSAUnohANA
#AIzaSyBAfHxkp5ngUakNyPDHkCkyHsLx21SGQnY
#AIzaSyDoVYESfwVs-7cnsAJ6ME22P-_-fdjWwig
#AIzaSyDgY_9XJD7GiqaOzBAKOtI3wBzesiaFPso
#AIzaSyAZUso2aa2GuCdLOkSpIGu2H16STaWoCPM

model = genai.GenerativeModel("gemini-2.5-flash")

# 2 File setup
input_file = "titles.txt"
output_folder = "ALL_STORIES"
os.makedirs(output_folder, exist_ok=True)
max_retries = 10 

# 3 Prompt template
PROMPT_TEMPLATE = """
You are an English story generator and MCQ creator.
Give me a story for a CEFR B1 level child based on “Sacred Festivals & Ritual Legends in Brahmanda Purana” about the story titled "{title}". 
The story should strictly between 450 and 500 words divided into 4 to 6 paragraphs.
Use British English spelling.


Based on it, Create 25 multiple-choice questions from the story. Each question must be in the form of a proper question, ending with a question mark, and not just a statement, that test understanding of the story’s content, not grammar or questions of imaginary.

Follow these strict conditions:

1. Each MCQ must have 6 options: A, B, C, D, E, and F.  
2. Option E must always be “All of the above are correct.”    
3. Option F must always be “None of the above is correct.”  
4. You MUST generate at least 3 questions where E is the correct answer and at least 3 questions where F is the correct answer (but no more than 4 of each).
   - For 'E' answers, options A, B, C, and D must all be verifiably correct from the story.
   - For 'F' answers, options A, B, C, and D must all be verifiably incorrect, out of sequence, or otherwise wrong.
   - Do NOT create contradictory rationales. If the answer is F, you must explain why A, B, C, *and* D are all wrong.
5. Provide a one-line rationale for why each correct was chosen.  
6. The questions must follow the sentence structure patterns and style. These include:
  
  a)   Extended “Be” Sentences
   1.  She is much taller than me.
   2.  This book is far more interesting than the one we read last week.
  b)   Subject + Verb + Object + Time/Reason
   3.  I studied hard for the exam because I wanted to pass.
   4.  She went to the store yesterday to buy some groceries.
  c)   Comparatives and Superlatives with Modifiers
   5.  My house is a bit bigger than my uncle’s.
   6.  That was the most exciting trip I have ever had.
  d)   Past Simple vs. Past Continuous
   7.  I was cooking dinner when my friends arrived.
   8.  While he was walking home, he saw a rainbow.
  e)   Future Tense (Will / Going to / Present Continuous for Plans)
   9.  I will probably join the football club next week.
   10. She is going to start a new job in September.
   11. We are meeting at the café at 6 p.m. tomorrow.
  f)   Modals (must, should, might, could, have to)
   12. You must not park your car here.
   13. She might go to the concert if she has time.
   14. I could help you with your homework later.
   15. They have to leave early to catch the train.     
  g)   Frequency Expressions and Time Connectors
   16. I rarely watch television these days.
   17. We often go hiking on weekends.
   18. After finishing dinner, he went for a walk.
  h)   Like / Want / Would like / Prefer + Infinitive or Gerund
   19. I prefer reading books to watching TV.
   20. She would like to visit London next summer.
   21. They like swimming in the sea.
  i)   Conditionals (Zero, First, Second)
   22. Zero Conditional: If you heat water, it boils.
   23. First Conditional: If it rains tomorrow, we will stay at home.
   24. Second Conditional: If I won the lottery, I would travel around the world.
  j)   Relative Clauses
   25. The teacher who helped me was very kind.
   26. This is the book that I borrowed from the library.
  k)   Linking Ideas with Connectors
   27. I like tennis, but I don’t like football.
   28. She studied hard, so she passed the exam.
   29. Although it was raining, we went for a walk.

Write your sentences using these B1-level patterns naturally.
7. Keep all questions focused on comprehension, logic, and reasoning, not grammar correction.
8. All questions must be phrased in the affirmative (positively). Do NOT use negative framing like "Which of these is NOT true?", "Which of these did Keshav NOT do?", or "All of the following are true EXCEPT...".
Output format:
---
Title: {title}

<450–500 word story in 4-6 paragraphs>


MCQs:
1. <Question>
A. ...
B. ...
C. ...
D. ...
E. All of the above are correct.
F. None of the above is correct.
✅ Correct answer: <letter>  
Rationale: <reason why this option is correct>
---
"""


# 4 Font/style function
def set_font_style(paragraph, font_name="Calibri", size=11, bold=False):
    if not paragraph.runs:
        paragraph.add_run()
    run = paragraph.runs[0]
    font = run.font
    font.name = font_name
    font.size = Pt(size)
    font.bold = bold
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# 5 Read titles
with open(input_file, "r", encoding="utf-8") as f:
    titles = [line.strip() for line in f if line.strip()]

# 6 Generate stories + MCQs
for title in tqdm(titles, desc="Generating stories"):
    prompt = PROMPT_TEMPLATE.format(title=title)
    
    mcqs = [] 
    generation_success = False 
    
    for attempt in range(max_retries):
        try:
            response = model.generate_content(prompt)
            text = response.text

           
            if "MCQs:" not in text:
                print(f"Warning: 'MCQs:' separator not found for title '{title}' (Attempt {attempt + 1}). Retrying...")
                time.sleep(1)
                continue
                
            story_text = text.split("MCQs:")[0].replace(f"Title: {title}", "").replace("Story:", "").strip()
            mcq_text = "MCQs:" + text.split("MCQs:")[1]

            # --- 2. Clean and Check Word Count ---
            story_text_cleaned = re.sub(r' {2,}', ' ', story_text)
            story_text_cleaned = re.sub(r'\s*\n\s*', '\n', story_text_cleaned)
            story_text_cleaned = re.sub(r'\n{2,}', '\n', story_text_cleaned)
            story_text_cleaned = story_text_cleaned.strip()
            
            word_count = len(story_text_cleaned.split())
            
            if not (word_count >= 460 and word_count <= 550): 
                print(f"Story for '{title}' not in 460-550 word range ({word_count} words) (Attempt {attempt + 1}). Regenerating...")
                time.sleep(35)
                continue # Regenerate

            current_mcqs = []
            current_q = {}
            for line in mcq_text.splitlines():
                line = line.strip()
                if not line:
                    continue
                    
                if line.strip().startswith(tuple(str(i) + "." for i in range(1, 26))):
                    if current_q:
                        current_mcqs.append(current_q)
                    current_q = {"question": line.strip(), "options": {}, "answer": None, "rationale": ""}
                elif any(line.strip().startswith(opt + ".") for opt in ["A","B","C","D","E","F"]):
                    if "options" in current_q:
                        opt_letter = line.strip()[0]
                        current_q["options"][opt_letter] = line.strip()
                elif line.strip().startswith("✅"):
                    if "answer" in current_q:
                        current_q["answer"] = line.strip().split(":")[-1].strip().upper()
                elif line.strip().lower().startswith("rationale:"):
                    if "rationale" in current_q:
                        current_q["rationale"] = line.strip().split(":", 1)[-1].strip()
                        
            if current_q: # Add the last question
                current_mcqs.append(current_q)
            
            # Count E and F answers
            e_count = sum(1 for q in current_mcqs if q.get("answer") == "E")
            f_count = sum(1 for q in current_mcqs if q.get("answer") == "F")

            # Check E/F count
            if e_count < 3 or f_count < 3 or e_count > 4 or f_count > 4:
                print(f"Failed E/F count for '{title}' (E={e_count}, F={f_count}) (Attempt {attempt + 1}). Regenerating...")
                time.sleep(35)
                continue # Regenerate

            # If we get here, all checks passed.
            print(f"Success for '{title}' (Words={word_count}, E={e_count}, F={f_count}) on attempt {attempt + 1}.")
            story_text = story_text_cleaned # Use the cleaned version
            mcqs = current_mcqs # Assign the validated MCQs
            generation_success = True
            break # Exit the retry loop

        except Exception as e:
            print(f"Error generating content for '{title}' (Attempt {attempt + 1}): {e}. Retrying...")
            time.sleep(35) # Wait longer after an error

    
    # If all retries failed, skip this title and move to the next
    if not generation_success:
        print(f"FATAL: Failed to generate a valid story for '{title}' after {max_retries} attempts. Skipping.")
        continue # Move to the next title in the main for-loop

    # 7 MCQ post-processing: Remove duplicates
    # The "forcing" logic is GONE. This is now safe.
    unique_mcqs = []
    seen_questions = set()
    for q in mcqs:
        if "question" in q:
            q_text = q["question"].lower().strip()
            if q_text not in seen_questions:
                unique_mcqs.append(q)
                seen_questions.add(q_text)
    mcqs = unique_mcqs


    # 8️⃣ Write Word doc
    doc = Document()

    # Title
    title_para = doc.add_paragraph()
    title_run = title_para.add_run(title)
    title_run.font.name = "Calibri (Headings)"
    title_run.font.size = Pt(16)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(0, 0, 0)  # Black
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER  # Center alignment

    # Story
    story_heading = doc.add_paragraph("Story:")
    set_font_style(story_heading, "Calibri (Body)", 12, bold=True)
    story_heading.alignment = WD_ALIGN_PARAGRAPH.LEFT # Reset alignment for heading

    # Split the story by newlines and add each as a separate paragraph
    paragraphs = story_text.split('\n')
    for para_text in paragraphs:
        if para_text.strip():  # Only add paragraphs that aren't empty
            story_para = doc.add_paragraph(para_text.strip())
            set_font_style(story_para, "Calibri (Body)", 12)

    # MCQs
    mcq_heading = doc.add_paragraph("MCQs:")
    set_font_style(mcq_heading, "Calibri (Body)", 12, bold=True)
    mcq_heading.alignment = WD_ALIGN_PARAGRAPH.LEFT # Reset alignment

    for i, q in enumerate(mcqs):
        if "question" not in q:
            print(f"Skipping malformed MCQ entry for title '{title}'")
            continue
            
        # Question text
        q_para = doc.add_paragraph(q["question"])
        set_font_style(q_para, "Calibri (Body)", 12, bold=True)
        q_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Options
        for opt in ["A","B","C","D","E","F"]:
            if opt in q.get("options", {}):
                o_para = doc.add_paragraph(q["options"][opt])
                set_font_style(o_para, "Calibri (Body)", 12, bold=False)
                o_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif opt == "E": # Ensure E and F always exist
                o_para = doc.add_paragraph("E. All of the above are correct.")
                set_font_style(o_para, "Calibri (Body)", 12, bold=False)
                o_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif opt == "F":
                o_para = doc.add_paragraph("F. None of the above is correct.")
                set_font_style(o_para, "Calibri (Body)", 12, bold=False)
                o_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Answer
        if q.get("answer"):
            a_para = doc.add_paragraph(f"✅ Correct answer: {q['answer']}")
            set_font_style(a_para, "Calibri (Body)", 12, bold=False)
            a_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Rationale
        if q.get("rationale"):
            r_para = doc.add_paragraph(f"Rationale: {q['rationale']}")
            set_font_style(r_para, "Calibri (Body)", 12, bold=False)
            r_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
        # Add a blank line for spacing
        #doc.add_paragraph()


    # Save file
    safe_title = re.sub(r'[\\/*?:"<>|]', "", title) # Remove invalid filename characters
    doc.save(os.path.join(output_folder, f"{safe_title}.docx"))

print(f"\n✅ All stories and MCQs saved in '{output_folder}' folder!")