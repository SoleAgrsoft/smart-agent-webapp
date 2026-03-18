import os
import streamlit as st
from dotenv import load_dotenv
from openai import AzureOpenAI
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt
from io import BytesIO

# -----------------------
# Load Environment
# -----------------------
load_dotenv()
endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
key = os.getenv("AZURE_OPENAI_KEY")
deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT")
speech_key = os.getenv("AZURE_SPEECH_KEY")
speech_region = os.getenv("AZURE_SPEECH_REGION")

if not endpoint or not key or not deployment:
    st.error("Azure OpenAI configuration missing")
    st.stop()
if not speech_key or not speech_region:
    st.error("Azure Speech configuration missing")
    st.stop()

# -----------------------
# OpenAI Client
# -----------------------
client = AzureOpenAI(
    api_key=key,
    api_version="2024-02-15-preview",
    azure_endpoint=endpoint
)

# -----------------------
# PPT Functions
# -----------------------
def style_slide(slide, title_frame, content_frame):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)  # dark blue

    # Title styling
    for paragraph in title_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(32)
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)

    # Content styling
    for paragraph in content_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(20)
            run.font.color.rgb = RGBColor(255, 255, 255)

def generate_ppt(design):
    prs = Presentation()

    # Title slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = str(design.get("title","Training"))
    slide.placeholders[1].text = str(design.get("audience",""))
    style_slide(slide, slide.shapes.title.text_frame, slide.placeholders[1].text_frame)

    # Learning Objectives
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Learning Objectives"
    tf = slide.shapes.placeholders[1].text_frame
    tf.clear()
    for obj in design.get("objectives", []):
        p = tf.add_paragraph()
        p.text = str(obj)
    style_slide(slide, slide.shapes.title.text_frame, tf)

    # Modules
    for module in design.get("modules", []):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = str(module)
        tf = slide.shapes.placeholders[1].text_frame
        tf.clear()
        p = tf.add_paragraph()
        p.text = f"Overview of {str(module)} with key concepts and examples"
        style_slide(slide, slide.shapes.title.text_frame, tf)

    # Assessment
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Assessment"
    tf = slide.shapes.placeholders[1].text_frame
    tf.clear()
    p = tf.add_paragraph()
    p.text = str(design.get("assessment","Knowledge check"))
    style_slide(slide, slide.shapes.title.text_frame, tf)

    buffer = BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer

# -----------------------
# Streamlit UI
# -----------------------
st.set_page_config(layout="wide")
st.title("🎓 Smart Conversational Agent")

if "design" not in st.session_state:
    st.session_state.design = {}

col1, col2 = st.columns([1,1])

# -----------------------
# LEFT PANEL: Voice Input
# -----------------------
with col1:
    st.subheader("🎤 Speak your query")
    html_code = f"""
    <script src="https://aka.ms/csspeech/jsbrowserpackageraw"></script>
    <button onclick="startRecognition()">🎤 Speak</button>
    <p id="speechText" style="font-weight:bold;"></p>
    <script>
    function startRecognition() {{
        var speechConfig = SpeechSDK.SpeechConfig.fromSubscription("{speech_key}", "{speech_region}");
        speechConfig.speechRecognitionLanguage = "en-IN";
        var audioConfig = SpeechSDK.AudioConfig.fromDefaultMicrophoneInput();
        var recognizer = new SpeechSDK.SpeechRecognizer(speechConfig, audioConfig);

        recognizer.recognizeOnceAsync(function(result) {{
            document.getElementById("speechText").innerText = result.text;
            const inputs = window.parent.document.querySelectorAll('input');
            if(inputs.length > 0){{
                inputs[0].value = result.text;
                inputs[0].dispatchEvent(new Event('input', {{ bubbles: true }}));
            }}
        }});
    }}
    </script>
    """
    st.components.v1.html(html_code, height=150)

    user_input = st.text_input("Your Query", key="title_input")

    if st.button("Generate PPT"):
        if not user_input:
            st.warning("Please speak or type a query")
            st.stop()
        try:
            # -----------------------
            # Call OpenAI
            # -----------------------
            response = client.chat.completions.create(
                model=deployment,
                messages=[
                    {"role": "system", "content": """
You are an AI that generates a complete training design based on a user's query.
User provides ONLY a query/topic.
Do NOT return JSON or code blocks.
Generate text with explicit labels:

Title: <generate a suitable training title based on the query>
Audience: <appropriate target audience>
Objectives:
- <objective 1>
- <objective 2>
- <objective 3>
- ...
Modules:
- <module 1>
- <module 2>
- ...
Assessment: <assessment activity>
Return ONLY text, clearly labeled as above.
""" },
                    {"role": "user", "content": user_input}
                ]
            )

            ai_text = response.choices[0].message.content.strip()

            # -----------------------
            # Parse AI response by labels
            # -----------------------
            title = ""
            audience = ""
            objectives = []
            modules = []
            assessment = ""

            mode = None
            for line in ai_text.splitlines():
                line = line.strip()
                if not line:
                    continue
                if line.startswith("Title:"):
                    title = line.replace("Title:", "").strip()
                elif line.startswith("Audience:"):
                    audience = line.replace("Audience:", "").strip()
                elif line.startswith("Objectives:"):
                    mode = "objectives"
                elif line.startswith("Modules:"):
                    mode = "modules"
                elif line.startswith("Assessment:"):
                    assessment = line.replace("Assessment:", "").strip()
                    mode = None
                elif line.startswith("-"):
                    if mode == "objectives":
                        objectives.append(line[1:].strip())
                    elif mode == "modules":
                        modules.append(line[1:].strip())

            # -----------------------
            # Save design in session
            # -----------------------
            design = {
                "title": title,
                "audience": audience,
                "objectives": objectives,
                "modules": modules,
                "assessment": assessment
            }
            st.session_state.design = design
            st.success("✅ PPT Generated!")

            # -----------------------
            # Speak Output
            # -----------------------
            objectives_text = ', '.join(objectives)
            modules_text = ', '.join(modules)
            speech_text = f"""
Training Title: {title}
Audience: {audience}
Objectives: {objectives_text}
Modules: {modules_text}
Assessment: {assessment}
"""
            tts_html = f"""
<script src="https://aka.ms/csspeech/jsbrowserpackageraw"></script>
<script>
var speechConfig = SpeechSDK.SpeechConfig.fromSubscription("{speech_key}", "{speech_region}");
speechConfig.speechSynthesisVoiceName = "en-IN-NeerjaNeural";
var synthesizer = new SpeechSDK.SpeechSynthesizer(speechConfig);
synthesizer.speakTextAsync(`{speech_text}`);
</script>
"""
            st.components.v1.html(tts_html)

        except Exception as e:
            st.error(f"Error: {e}")

# -----------------------
# RIGHT PANEL: PPT Preview
# -----------------------
with col2:
    st.subheader("📊 Preview")
    design = st.session_state.design
    if design:
        st.markdown(f"### {design.get('title','Training')}")
        st.write("**Audience:**", design.get("audience",""))
        st.markdown("### Objectives")
        for obj in design.get("objectives",[]):
            st.write("•", obj)
        st.markdown("### Modules")
        for m in design.get("modules",[]):
            st.write("•", m)
        st.markdown("### Assessment")
        st.write(design.get("assessment",""))

        ppt_file = generate_ppt(design)
        st.download_button(
            "⬇ Download PPT",
            data=ppt_file,
            file_name="training_slides.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )