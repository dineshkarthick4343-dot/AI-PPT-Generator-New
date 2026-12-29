import streamlit as st
from google import genai
from pptx import Presentation
from pptx.util import Inches, Pt
from io import BytesIO

st.set_page_config(page_title="AI PPT Generator")

st.title("AI PPT Generator")
st.write("Create PPT using Generative AI")

topic = st.text_input("Enter your PPT Topic")
slides = st.slider("Number of Slides", 3, 10, 5)

if st.button("Generate PPT"):

    if not topic:
        st.warning("Enter a topic")
    else:
        try:
            client = genai.Client(
                api_key=st.secrets["GEMINI_API_KEY"]
            )

            prompt = f"""
            Create a presentation about {topic}.
            Give exactly {slides} slides.
            Each slide must have a title
            and four short bullet points.
            Use simple English.
            """

            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=prompt
            )

            prs = Presentation()

            slide_content = response.text.split("\n\n")

            for content in slide_content:
                if not content.strip():
                    continue

                slide = prs.slides.add_slide(
                    prs.slide_layouts[1]
                )

                lines = content.split("\n")

                slide.shapes.title.text = lines[0][:100]

                body = slide.placeholders[1].text_frame
                body.clear()

                for line in lines[1:]:
                    p = body.add_paragraph()
                    p.text = line.strip("- •")
                    p.font.size = Pt(20)

            output = BytesIO()
            prs.save(output)
            output.seek(0)

            st.download_button(
                "Download PPT",
                data=output,
                file_name="AI_Presentation.pptx"
            )

            st.success("PPT Generated Successfully!")

        except Exception as e:
            st.error(str(e)) 