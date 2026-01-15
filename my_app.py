from docx import Document
from docx.shared import Inches
import pyttsx3

# enable or disable voice (set False if you don't want audio)
ENABLE_VOICE = False

# function to speak text
def speak(text):
    if ENABLE_VOICE:
        pyttsx3.speak(text)

# create a new word document
document = Document()

# add profile image at the top of the CV
document.add_picture(
    "me.png",
    width=Inches(2.0),
)

# taking name, phone number and email from user
name = input("What is your name? ")
speak("Hello " + name + " how are you today?")

phone_number = input("What is your phone number? ")
email = input("What is your email? ")

# add name, phone number and email in one line
document.add_paragraph(
    name + " | " + phone_number + " | " + email)

document.add_heading("About Me")
about_me = input("Tell about yourself: ")
document.add_paragraph(about_me)

document.add_heading("Work Experience")

p = document.add_paragraph()

company = input("Enter company: ")
from_date = input("From date: ")
to_date = input("To date: ")

# company name in bold and dates in italic
p.add_run(company + " ").bold = True
p.add_run(from_date + " - " + to_date + "\n").italic = True

experience_details = input(
    f"Describe your experience at {company}: "
)
p.add_run(experience_details)

while True:
    has_more_experiences = input(
        "Do you have more experiences? (yes/no): "
    ).strip().lower()

    if has_more_experiences in ("yes", "y"):
        p = document.add_paragraph()

        company = input("Enter company: ")
        from_date = input("From date: ")
        to_date = input("To date: ")

        p.add_run(company + " ").bold = True
        p.add_run(from_date + " - " + to_date + "\n").italic = True

        experience_details = input(
            f"Describe your experience at {company}: "
        )
        p.add_run(experience_details)
    else:
        break

#Add skills section
document.add_heading("Skills")

skill = input("Enter skill: ")
p = document.add_paragraph(skill)
p.style = "List Bullet"

# add more skills if user wants
while True:
    has_more_skills = input(
        "Do you have more skills? (yes/no): "
    ).strip().lower()

    if has_more_skills in ("yes", "y"):
        skill = input("Enter skill: ")
        p = document.add_paragraph(skill)
        p.style = "List Bullet"
    else:
        break

#Footer
section = document.sections[0]
footer = section.footer
footer.paragraphs[0].text = (
    "Generated using Python | python-docx | CV Generator Project"
)

# save the document
file_name = name.replace(" ", "_") + "_CV.docx"
document.save(file_name)
