from docx import Document
from docx.shared import Inches

import pyttsx3

def speak(txt):
    pyttsx3.speak(txt)

def add_experience(company, from_date, to_date, job_title, experience_details):

    p = document.add_paragraph()
    
    p.add_run(job_title + '\n').bold = True
    p.add_run(company + '\n').italic = True
    p.add_run(from_date + ' - ' + to_date + '\n').italic = True
    
    p.add_run(experience_details + '\n\n')
    
def add_skill(skill):
    document.add_paragraph(skill, style='List Bullet')



document = Document()

# Profile picture
document.add_picture('selfie.jpeg', width=Inches(2))

# name, phone number, email details
name = 'Joseph Lepiscopo'
phone_number = '941-704-9014'
email = 'joeycentral@gmail.com'

document.add_paragraph(
    name + ' | ' + phone_number + ' | ' + email
)

# about me
document.add_heading('About me')

about_me = 'Full Stack Software Engineer with experience building scalable Java applications and microservices for \
production environments. Skilled in designing secure RESTful APIs, optimizing PostgreSQL database performance, \
and delivering cloud-native solutions using Spring Boot, Angular, and AWS. Comfortable owning features end-to-end, \
from backend services to responsive UIs, and collaborating with cross-functional teams in Agile environments. \
Passionate about clean code, reliable systems, and continuously improving system security and performance. '

document.add_paragraph(about_me)

# work experience
document.add_heading('Work Experience')


experience_details = 'In this role, I designed and maintained Java‑based RESTful APIs using Spring Boot and AWS ECS to support \
    mission‑critical dealer information systems used across the company. I regularly analyzed production behaviors, refactored \
    services, and optimized PostgreSQL schemas and queries to improve response times and stability for high‑traffic endpoints. \
    I implemented secure API patterns by tokenizing sensitive client data with Turing‑based technologies and using \
    vulnerability‑scanning tools to identify and remediate security issues, helping the team reduce risk and maintain compliance \
    with internal security standards. Day to day, I partnered with product managers, QA engineers, and infrastructure teams, \
    using Docker and Git‑based workflows to plan, build, and deploy reliable features into both production and non‑production \
    environments.'

add_experience('Cognizant', 'January 2020', 'December 2022', 'Software Engineer', experience_details)

experience_details = 'During my time at Revature, I completed an intensive full stack Java program where I engineered several \
    applications, including an Expense Reimbursement System, a D&D Character Management System, and the Revature Project Manager.\
    I implemented end‑to‑end features using Java, Spring Boot, Angular, TypeScript, and PostgreSQL, designing and consuming RESTful \
    APIs with clear contracts, robust error handling, and authentication. I modeled relational data with PostgreSQL and ORM tools, \
    tuned queries and mappings, and enhanced the Revature Project Manager API by refining features, improving database performance, \
    and integrating AWS S3 with secure access patterns for uploaded artifacts. Throughout each project, I wrote unit tests with \
    JUnit and Mockito, contributed to functional test scenarios with Cucumber, and practiced Agile methods and pair programming \
    to iterate quickly, share knowledge, and maintain consistent code quality.'

add_experience('Revature', 'October 2019', 'December 2019', 'Software Developer', experience_details)

# Skills

document.add_heading('Skills')

skills = [
    'Java',
    'Spring Boot',
    'Angular',
    'TypeScript',
    'PostgreSQL',
    'AWS',
    'Docker',
    'Git',
    'AWS',
    'Docker',
    'Microservices',
    'RESTful APIs',
    'Agile',
    'Pair Programming',
    'Junit',
    'Mockito',
    'Cucumber'
]

for skill in skills:
    add_skill(skill)
    
# footer
section = document.sections[0]
footer = section.footer
p = footer.paragraphs[0]
p.text = 'CV generated using Python and Docx'

document.save('cv.docx')