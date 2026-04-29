from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN

def create_presentation():
    prs = Presentation()

    def add_slide(title_text, content_text):
        slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(slide_layout)

        # Title Formatting
        title = slide.shapes.title
        title.text = title_text
        title_para = title.text_frame.paragraphs[0]
        title_para.alignment = PP_ALIGN.CENTER
        title_para.font.size = Pt(36)
        title_para.font.bold = True
        title_para.font.name = 'Calibri'

        # Content Formatting
        content_box = slide.placeholders[1]
        text_frame = content_box.text_frame
        text_frame.word_wrap = True
        text_frame.clear()

        paragraphs = content_text.split('\n\n')
        for p_text in paragraphs:
            lines = p_text.split('\n')
            for line in lines:
                if not line.strip():
                    continue

                p = text_frame.add_paragraph()
                p.text = line.strip()
                p.font.size = Pt(22)
                p.font.name = 'Calibri'
                p.alignment = PP_ALIGN.JUSTIFY
                p.space_after = Pt(14)

    # =========================
    # SLIDE 1: TITLE SLIDE
    # =========================
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)

    title = slide.shapes.title
    title.text = "POWERPOINT PRESENTATION\nAI VS HUMAN TEXT DETECTOR"
    for p in title.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(32)
        p.font.bold = True

    subtitle = slide.placeholders[1]
    subtitle.text_frame.clear()

    sub_text = [
        "FOR",
        "MACHINE LEARNING BASED TEXT CLASSIFICATION SYSTEM",
        "",
        "Your Name",
        "Register Number: __________",
        "Guide Name: __________"
    ]

    for line in sub_text:
        p = subtitle.text_frame.add_paragraph()
        p.text = line
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(20)
        if line in ["MACHINE LEARNING BASED TEXT CLASSIFICATION SYSTEM"]:
            p.font.bold = True
        p.space_after = Pt(10)

    # =========================
    # INTRODUCTION
    # =========================
    add_slide("INTRODUCTION",
        "With the rapid advancement of Artificial Intelligence, text generation models have become highly sophisticated and capable of producing human-like content.\n\n"
        "The AI vs Human Text Detector project aims to build a machine learning model that can accurately classify whether a given text is AI-generated or human-written.\n\n"
        "The system uses Natural Language Processing techniques and supervised learning algorithms to analyze textual patterns and provide real-time predictions through a web application interface."
    )

    # =========================
    # ABSTRACT
    # =========================
    add_slide("ABSTRACT",
        "This project presents a machine learning-based text classification system designed to detect AI-generated content.\n\n"
        "The workflow includes data collection, preprocessing, feature extraction using TF-IDF, model training, and evaluation.\n\n"
        "Multiple classification algorithms are implemented and compared to select the most accurate model. The final system is deployed using Streamlit to provide a real-time prediction interface."
    )

    # =========================
    # EXISTING SYSTEM
    # =========================
    add_slide("EXISTING SYSTEM",
        "Currently, detection of AI-generated text is mainly performed manually or using plagiarism detection tools.\n\n"
        "Traditional systems are not specifically designed to detect AI-written content and often fail to provide reliable accuracy.\n\n"
        "Most existing solutions lack real-time web interfaces and scalable architecture."
    )

    # =========================
    # DEMERITS
    # =========================
    add_slide("DEMERITS",
        "Manual verification is time-consuming and prone to human error.\n\n"
        "Plagiarism tools cannot detect original AI-generated content.\n\n"
        "Heuristic-based detection methods lack robustness and scalability.\n\n"
        "Many systems do not provide real-time prediction capabilities."
    )

    # =========================
    # PROPOSED SYSTEM
    # =========================
    add_slide("PROPOSED SYSTEM",
        "The proposed system implements a supervised machine learning approach for AI vs Human text classification.\n\n"
        "Text preprocessing techniques such as tokenization, stopword removal, and normalization are applied.\n\n"
        "TF-IDF is used for feature extraction, and classification algorithms like Logistic Regression, Naïve Bayes, and Random Forest are implemented.\n\n"
        "The final model is deployed using Streamlit to allow users to input text and receive instant predictions."
    )

    # =========================
    # MERITS
    # =========================
    add_slide("MERITS",
        "Provides high accuracy in text classification.\n\n"
        "Supports real-time prediction through web deployment.\n\n"
        "Scalable and user-friendly interface.\n\n"
        "Helps maintain academic integrity and content authenticity."
    )

    # =========================
    # ENVIRONMENTAL REQUIREMENTS
    # =========================
    add_slide("ENVIRONMENTAL REQUIREMENTS",
        "Software Requirements\n"
        "Operating System : Windows 10 or later\n"
        "Programming Language : Python\n"
        "Framework : Streamlit\n"
        "Libraries : pandas, numpy, scikit-learn, nltk\n\n"
        "Hardware Requirements\n"
        "Processor : Intel i3 or above\n"
        "RAM : Minimum 4GB\n"
        "Hard Disk : Minimum 10GB"
    )

    # =========================
    # LIST OF MODULES
    # =========================
    add_slide("LIST OF MODULES",
        "Data Collection Module\n"
        "Data Preprocessing Module\n"
        "Feature Extraction Module\n"
        "Model Training Module\n"
        "Model Evaluation Module\n"
        "Deployment Module"
    )

    # =========================
    # SYSTEM ARCHITECTURE
    # =========================
    add_slide("SYSTEM ARCHITECTURE",
        "User Input Text\n"
        "Text Preprocessing\n"
        "Feature Extraction (TF-IDF)\n"
        "Machine Learning Model\n"
        "Prediction Output (AI or Human)"
    )

    # =========================
    # CONCLUSION
    # =========================
    add_slide("CONCLUSION",
        "The AI vs Human Text Detector project demonstrates how machine learning techniques can effectively classify text authenticity.\n\n"
        "By combining NLP preprocessing, TF-IDF feature extraction, and supervised learning algorithms, the system achieves reliable prediction accuracy.\n\n"
        "The deployment through a Streamlit web application ensures accessibility and real-time usability."
    )

    # =========================
    # FUTURE WORK
    # =========================
    add_slide("FUTURE WORK",
        "Future enhancements include integrating deep learning models such as LSTM and transformer-based architectures.\n\n"
        "The system can be extended to support multilingual detection.\n\n"
        "Cloud deployment and API integration can improve scalability for enterprise-level applications."
    )

    # Save File
    output_filename = "AI_vs_Human_Text_Detector_Presentation.pptx"
    prs.save(output_filename)
    print(f"Presentation successfully created as '{output_filename}'!")

if __name__ == "__main__":
    create_presentation()