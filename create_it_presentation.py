from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# Create a presentation object
prs = Presentation()

def add_title_slide(prs, title, subtitle=""):
    """Add title slide to presentation"""
    slide_layout = prs.slide_layouts[0]  # Title slide layout
    slide = prs.slides.add_slide(slide_layout)
    
    title_placeholder = slide.shapes.title
    subtitle_placeholder = slide.placeholders[1]
    
    title_placeholder.text = title
    if subtitle:
        subtitle_placeholder.text = subtitle
    
    # Style title
    title_placeholder.text_frame.paragraphs[0].font.size = Pt(44)
    title_placeholder.text_frame.paragraphs[0].font.bold = True
    title_placeholder.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

def add_content_slide(prs, title, bullet_points):
    """Add content slide with bullet points"""
    slide_layout = prs.slide_layouts[1]  # Title and content layout
    slide = prs.slides.add_slide(slide_layout)
    
    title_placeholder = slide.shapes.title
    content_placeholder = slide.placeholders[1]
    
    title_placeholder.text = title
    
    # Style title
    title_placeholder.text_frame.paragraphs[0].font.size = Pt(36)
    title_placeholder.text_frame.paragraphs[0].font.bold = True
    title_placeholder.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Add bullet points
    text_frame = content_placeholder.text_frame
    text_frame.clear()
    
    for i, point in enumerate(bullet_points):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = point
        p.level = 0
        p.font.size = Pt(18)

# Slide 1: Title Slide
add_title_slide(prs, "Information Technology Overview", "A Comprehensive Introduction to IT")

# Slide 2: What is IT?
add_content_slide(prs, "What is Information Technology (IT)?", [
    "The use of computers and technology to store, retrieve, and transmit data",
    "Encompasses hardware, software, networks, and services",
    "Essential for modern business operations and daily life",
    "Enables digital transformation across industries",
    "Connects people and organizations globally"
])

# Slide 3: Key IT Components
add_content_slide(prs, "Key IT Components", [
    "Hardware: Physical components (computers, servers, devices)",
    "Software: Programs and applications that run on hardware",
    "Networks: Systems that connect devices and enable communication",
    "Data: Information stored, processed, and transmitted",
    "People: IT professionals who manage and support systems"
])

# Slide 4: IT Infrastructure
add_content_slide(prs, "IT Infrastructure", [
    "Servers and Data Centers: Centralized computing resources",
    "Network Equipment: Routers, switches, firewalls",
    "Storage Systems: Data storage and backup solutions",
    "End-user Devices: Computers, tablets, smartphones",
    "Internet Connectivity: Broadband and wireless connections"
])

# Slide 5: Cybersecurity Fundamentals
add_content_slide(prs, "Cybersecurity Fundamentals", [
    "Protecting digital assets from threats and attacks",
    "Firewalls and Antivirus Software",
    "Data Encryption and Secure Communication",
    "Access Control and Authentication",
    "Regular Security Updates and Patches",
    "Employee Training and Awareness"
])

# Slide 6: Cloud Computing
add_content_slide(prs, "Cloud Computing", [
    "On-demand access to computing resources over the internet",
    "Infrastructure as a Service (IaaS)",
    "Platform as a Service (PaaS)",
    "Software as a Service (SaaS)",
    "Benefits: Scalability, cost-efficiency, flexibility",
    "Major providers: AWS, Microsoft Azure, Google Cloud"
])

# Slide 7: Data Management
add_content_slide(prs, "Data Management", [
    "Collection, storage, and organization of data",
    "Database Management Systems (DBMS)",
    "Data Analytics and Business Intelligence",
    "Big Data and Data Warehousing",
    "Data Backup and Recovery",
    "Data Privacy and Compliance (GDPR, CCPA)"
])

# Slide 8: IT Career Paths
add_content_slide(prs, "IT Career Paths", [
    "Software Development and Programming",
    "Network Administration and Engineering",
    "Cybersecurity Specialist",
    "Database Administrator",
    "Cloud Architect",
    "IT Support and Help Desk",
    "Project Management",
    "Data Analyst and Data Scientist"
])

# Slide 9: Future of IT
add_content_slide(prs, "Future of IT", [
    "Artificial Intelligence and Machine Learning",
    "Internet of Things (IoT)",
    "5G and Advanced Networking",
    "Quantum Computing",
    "Augmented and Virtual Reality",
    "Blockchain Technology",
    "Edge Computing",
    "Green IT and Sustainable Technology"
])

# Slide 10: Thank You
slide_layout = prs.slide_layouts[5]  # Blank slide layout
slide = prs.slides.add_slide(slide_layout)

# Add thank you text box
left = Inches(2)
top = Inches(3)
width = Inches(6)
height = Inches(2)

text_box = slide.shapes.add_textbox(left, top, width, height)
text_frame = text_box.text_frame
text_frame.text = "Thank You!"

# Style thank you text
p = text_frame.paragraphs[0]
p.font.size = Pt(48)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 51, 102)
p.alignment = PP_ALIGN.CENTER

# Add subtitle
p2 = text_frame.add_paragraph()
p2.text = "Questions & Discussion"
p2.font.size = Pt(24)
p2.font.color.rgb = RGBColor(102, 102, 102)
p2.alignment = PP_ALIGN.CENTER

# Save the presentation
prs.save('IT_Presentation.pptx')
print("✅ IT Presentation created successfully!")
print("📁 File saved as: IT_Presentation.pptx")
print("📊 Total slides: 10")
print("\nSlide overview:")
print("1. Title Slide - Information Technology Overview")
print("2. What is IT?")
print("3. Key IT Components")
print("4. IT Infrastructure")
print("5. Cybersecurity Fundamentals")
print("6. Cloud Computing")
print("7. Data Management")
print("8. IT Career Paths")
print("9. Future of IT")
print("10. Thank You Slide")
