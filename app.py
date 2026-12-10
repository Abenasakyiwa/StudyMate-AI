
import streamlit as st
import re
import random
from collections import Counter
from datetime import date, timedelta
from io import BytesIO

import pypdf
from docx import Document
from pptx import Presentation


# ==========================================
# PAGE SETTINGS
# ==========================================

st.set_page_config(
    page_title="StudyMate AI",
    page_icon="📚",
    layout="wide",
    initial_sidebar_state="expanded"
)


# ==========================================
# LOAD CSS
# ==========================================

try:
    with open("style.css", "r", encoding="utf-8") as file:
        st.markdown(
            f"<style>{file.read()}</style>",
            unsafe_allow_html=True
        )
except FileNotFoundError:
    pass

# ==========================================
# A.S. PERSONAL WATERMARK
# ==========================================

st.markdown(
    """
    <div style="
        position: fixed;
        top: 50%;
        left: 50%;
        transform: translate(-50%, -50%);
        font-size: 180px;
        font-weight: 900;
        letter-spacing: 12px;
        color: #9167B1;
        opacity: 0.13;
        pointer-events: none;
        user-select: none;
        z-index: 0;
        line-height: 1;
        white-space: nowrap;
    ">
        A.S.
    </div>
    """,
    unsafe_allow_html=True
)


# ==========================================
# SESSION STATE
# ==========================================

defaults = {
    "note_content": "",
    "uploaded_name": "",
    "summary": "",
    "quiz_questions": [],
    "quiz_submitted": False,
    "quiz_score": None,
    "quiz_user_answers": [],
    "flashcards": [],
    "flashcard_index": 0,
    "flashcard_revealed": False,
    "flashcard_ratings": {},
    "study_plan": [],
    "selected_page": "Dashboard",
    "assistant_messages": []
}

for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ==========================================
# TEXT PROCESSING
# ==========================================

STOP_WORDS = {
    "this", "that", "with", "from", "have", "which",
    "their", "there", "where", "when", "what", "will",
    "would", "could", "should", "about", "into", "also",
    "than", "then", "they", "them", "these", "those",
    "been", "being", "were", "your", "some", "such",
    "each", "more", "most", "other", "only", "because",
    "between", "through", "therefore", "however", "while",
    "after", "before", "during", "does", "doing", "done",
    "very", "much", "many", "just", "like", "make",
    "made", "over", "under", "again", "once", "here",
    "also", "using", "used", "use", "can", "may",
    "must", "shall", "should", "its", "it's", "our",
    "are", "was", "were", "has", "had", "have", "the",
    "and", "for", "but", "not", "you", "all", "any",
    "one", "two", "who", "how", "why", "get", "got"
}


def extract_text(uploaded_file):

    filename = uploaded_file.name.lower()

    if filename.endswith(".txt"):
        return uploaded_file.getvalue().decode(
            "utf-8", errors="replace"
        )

    elif filename.endswith(".pdf"):
        reader = pypdf.PdfReader(uploaded_file)

        return "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        )

    elif filename.endswith(".docx"):
        document = Document(
            BytesIO(uploaded_file.getvalue())
        )

        return "\n".join(
            paragraph.text
            for paragraph in document.paragraphs
        )

    elif filename.endswith(".pptx"):
        presentation = Presentation(
            BytesIO(uploaded_file.getvalue())
        )

        slide_text = []

        for slide in presentation.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    slide_text.append(shape.text)

        return "\n".join(slide_text)

    return ""


def clean_sentences(text):

    sentences = re.split(r'(?<=[.!?])\s+', text)

    return [
        sentence.strip()
        for sentence in sentences
        if len(sentence.split()) >= 5
    ]


def get_keywords(text):

    words = re.findall(r'\b[a-zA-Z]{3,}\b', text.lower())

    return [
        word for word in words
        if word not in STOP_WORDS
    ]


# ==========================================
# SMART NOTE SEARCH
# ==========================================

def find_relevant_sentences(notes, question, limit=4):

    sentences = clean_sentences(notes)
    question_words = set(get_keywords(question))

    if not question_words:
        return []

    scored_sentences = []

    for sentence in sentences:

        sentence_words = set(get_keywords(sentence))

        if not sentence_words:
            continue

        matches = question_words.intersection(sentence_words)

        if not matches:
            continue

        score = len(matches) / len(question_words)

        # Give a small bonus when several query words appear.
        score += len(matches) / len(sentence_words) * 0.3

        scored_sentences.append((score, sentence))

    scored_sentences.sort(
        key=lambda item: item[0],
        reverse=True
    )

    return [
        sentence
        for score, sentence in scored_sentences[:limit]
        if score > 0
    ]


def answer_from_notes(notes, question):

    results = find_relevant_sentences(
        notes,
        question,
        limit=4
    )

    if not results:
        return (
            "I couldn't find a clear answer to that question "
            "in your uploaded notes.\n\n"
            "Try using different keywords or check whether "
            "the topic is covered in your notes."
        )

    answer = "Here is what I found in your notes:\n\n"

    for sentence in results:
        answer += f"• {sentence}\n\n"

    return answer.strip()


# ==========================================
# SIMPLE EXPLANATIONS
# ==========================================

def explain_topic(notes, topic):

    results = find_relevant_sentences(
        notes,
        topic,
        limit=3
    )

    if not results:
        return (
            f"I couldn't find enough information about "
            f"'{topic}' in your uploaded notes."
        )

    explanation = (
        f"Let's understand **{topic}** in simple terms.\n\n"
    )

    explanation += (
        "Your notes explain it through these main points:\n\n"
    )

    for sentence in results:
        explanation += f"• {sentence}\n\n"

    explanation += (
        "\n**In simple words:** These points describe "
        f"what {topic} means and how it relates to your topic. "
        "Use the original notes to check the full explanation."
    )

    return explanation


# ==========================================
# IMPORTANT TOPICS
# ==========================================

def find_important_topics(notes, limit=10):

    keywords = get_keywords(notes)

    frequency = Counter(keywords)

    return frequency.most_common(limit)


# ==========================================
# SMART STUDY SUGGESTIONS
# ==========================================

def get_study_suggestions():

    suggestions = []

    score = st.session_state["quiz_score"]
    questions = st.session_state["quiz_questions"]

    ratings = st.session_state["flashcard_ratings"]

    difficult_count = list(
        ratings.values()
    ).count("Difficult")

    if score is not None and questions:

        percentage = score / len(questions) * 100

        if percentage < 50:
            suggestions.append(
                "Your quiz score is below 50%. "
                "Review the notes carefully before trying another quiz."
            )

        elif percentage < 80:
            suggestions.append(
                "You're making progress. Review the questions "
                "you answered incorrectly."
            )

        else:
            suggestions.append(
                "Great quiz performance! Try another quiz "
                "to check that you remember the material."
            )

    if difficult_count > 0:

        suggestions.append(
            f"You marked {difficult_count} flashcard(s) as difficult. "
            "Give those topics extra attention."
        )

    if not suggestions:

        suggestions.append(
            "Upload your notes, complete a quiz and review "
            "your flashcards to receive study suggestions."
        )

    return suggestions


# ==========================================
# SUMMARY
# ==========================================

def summarize_notes(text):

    sentences = clean_sentences(text)

    if not sentences:
        return "Not enough readable text to create a summary."

    frequency = Counter(get_keywords(text))

    if not frequency:
        return "Not enough useful text to create a summary."

    scored = []

    for sentence in sentences:

        words = get_keywords(sentence)

        if not words:
            continue

        score = sum(
            frequency[word] for word in words
        )

        score = score / len(words)

        scored.append((score, sentence))

    top = sorted(
        scored,
        key=lambda item: item[0],
        reverse=True
    )[:5]

    return "\n\n".join(
        sentence for score, sentence in top
    )


# ==========================================
# QUIZ GENERATOR
# ==========================================

def generate_quiz(text):

    sentences = clean_sentences(text)
    frequency = Counter(get_keywords(text))

    if len(sentences) < 2 or len(frequency) < 4:
        return []

    random.shuffle(sentences)

    questions = []

    for sentence in sentences:

        words = get_keywords(sentence)

        possible_answers = [
            word for word in words
            if len(word) > 4
        ]

        if not possible_answers:
            continue

        answer = max(
            possible_answers,
            key=lambda word: frequency[word]
        )

        question = re.sub(
            rf'\b{re.escape(answer)}\b',
            "________",
            sentence,
            count=1,
            flags=re.IGNORECASE
        )

        distractors = [
            word for word in frequency
            if word != answer
        ]

        if len(distractors) < 3:
            continue

        options = random.sample(distractors, 3)
        options.append(answer)
        random.shuffle(options)

        questions.append({
            "question": question,
            "answer": answer,
            "options": options,
            "explanation": sentence
        })

        if len(questions) >= 10:
            break

    return questions


# ==========================================
# FLASHCARD GENERATOR
# ==========================================

def generate_flashcards(text):

    sentences = clean_sentences(text)
    frequency = Counter(get_keywords(text))

    if not sentences or len(frequency) < 2:
        return []

    random.shuffle(sentences)

    cards = []

    for sentence in sentences:

        words = get_keywords(sentence)

        possible_answers = [
            word for word in words
            if len(word) > 4
        ]

        if not possible_answers:
            continue

        answer = max(
            possible_answers,
            key=lambda word: frequency[word]
        )

        question = re.sub(
            rf'\b{re.escape(answer)}\b',
            "________",
            sentence,
            count=1,
            flags=re.IGNORECASE
        )

        cards.append({
            "question": question,
            "answer": answer
        })

        if len(cards) >= 20:
            break

    return cards


# ==========================================
# NAVIGATION
# ==========================================

def navigate_to(destination):

    st.session_state["selected_page"] = destination


# ==========================================
# SIDEBAR
# ==========================================

with st.sidebar:

    st.markdown(
        """
        <div class="brand">
            <div class="brand-icon">✿</div>
            <div>
                <div class="brand-name">StudyMate</div>
                <div class="brand-subtitle">YOUR STUDY SPACE</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.divider()

    st.markdown(
        '<p class="sidebar-label">MENU</p>',
        unsafe_allow_html=True
    )

    page = st.radio(
        "Navigation",
        [
            "Dashboard",
            "Study Notes",
            "Summariser",
            "Practice Quizzes",
            "Flashcards",
            "Study Planner",
            "Smart Study Assistant"
        ],
        label_visibility="collapsed",
        key="selected_page"
    )

    st.divider()

    st.markdown(
        """
        <div class="sidebar-footer">
            <div class="footer-heart">♡</div>
            <b>Keep learning.</b>
            <p>Small steps lead to big progress.</p>
        </div>
        """,
        unsafe_allow_html=True
    )


# ==========================================
# DASHBOARD
# ==========================================

if page == "Dashboard":

    st.markdown(
        '<p class="eyebrow">YOUR PERSONAL STUDY SPACE</p>',
        unsafe_allow_html=True
    )

    st.title("Welcome to StudyMate 💜")

    st.write(
        "A little space to learn, practise and grow."
    )

    st.markdown(
        """
        <div class="welcome-banner">
            <div>
                <div class="banner-small">YOUR LEARNING JOURNEY</div>
                <h2>Study smarter, one step at a time.</h2>
                <p>Organise your notes, test your knowledge
                and stay on top of your studies.</p>
            </div>
            <div class="banner-decoration">✿</div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.subheader("Your study tools")

    st.caption("Choose a feature to get started.")

    feature_data = [
        ("📖", "Study Notes", "Upload and view your lecture notes."),
        ("✨", "Summariser", "Turn your notes into short summaries."),
        ("📝", "Practice Quizzes", "Test what you have learned."),
        ("🗂️", "Flashcards", "Improve your memory through recall."),
        ("📅", "Study Planner", "Organise your study timetable."),
        ("🧠", "Smart Study Assistant", "Get help using your uploaded notes.")
    ]

    for row_start in range(0, len(feature_data), 3):

        columns = st.columns(3)

        for column, item in zip(
            columns,
            feature_data[row_start:row_start + 3]
        ):

            icon, title, description = item

            with column:

                with st.container(border=True):

                    st.markdown(
                        f'<div class="feature-icon">{icon}</div>',
                        unsafe_allow_html=True
                    )

                    st.markdown(f"**{title}**")

                    st.caption(description)

                    st.button(
                        "Open feature",
                        key=f"open_{title}",
                        use_container_width=True,
                        on_click=navigate_to,
                        args=(title,)
                    )

    st.subheader("Your progress")

    plan = st.session_state["study_plan"]

    completed = sum(
        session["completed"] for session in plan
    )

    total = len(plan)

    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric("Study sessions", total)

    with col2:
        st.metric("Completed", completed)

    with col3:

        percentage = (
            round(completed / total * 100)
            if total else 0
        )

        st.metric("Progress", f"{percentage}%")

    if total:
        st.progress(completed / total)
    else:
        st.info(
            "Create a study plan to start tracking your progress."
        )


# ==========================================
# STUDY NOTES
# ==========================================

elif page == "Study Notes":

    st.title("📖 Study Notes")

    st.write(
        "Upload your lecture materials and keep your notes in one place."
    )

    st.markdown(
        """
        <div class="upload-intro">
            <b>Bring your study materials.</b>
            <p>Supported formats: PDF, DOCX, PPTX and TXT.</p>
        </div>
        """,
        unsafe_allow_html=True
    )

    uploaded_file = st.file_uploader(
        "Choose or drag your notes here",
        key="notes_upload"
    )

    if uploaded_file is not None:

        allowed_extensions = (
            ".pdf", ".docx", ".pptx", ".txt"
        )

        if not uploaded_file.name.lower().endswith(
            allowed_extensions
        ):

            st.error(
                "Please upload a PDF, DOCX, PPTX or TXT file."
            )

        else:

            try:

                new_text = extract_text(uploaded_file)

                if new_text.strip():

                    if new_text != st.session_state["note_content"]:

                        st.session_state["note_content"] = new_text
                        st.session_state["uploaded_name"] = uploaded_file.name
                        st.session_state["summary"] = ""
                        st.session_state["quiz_questions"] = []
                        st.session_state["quiz_submitted"] = False
                        st.session_state["quiz_score"] = None
                        st.session_state["flashcards"] = []
                        st.session_state["flashcard_index"] = 0
                        st.session_state["flashcard_revealed"] = False
                        st.session_state["flashcard_ratings"] = {}
                        st.session_state["assistant_messages"] = []

                    st.success(
                        f"Successfully uploaded: {uploaded_file.name}"
                    )

                    st.subheader("Your uploaded notes")

                    with st.expander("Preview your notes"):
                        st.text(
                            st.session_state["note_content"][:5000]
                        )

                else:

                    st.warning(
                        "No readable text was found in this file."
                    )

            except Exception as error:

                st.error(
                    f"Could not read this file: {error}"
                )

    if st.session_state["note_content"]:

        st.info(
            f"Currently loaded: {st.session_state['uploaded_name']}"
        )

    else:

        st.info("Your uploaded notes will appear here.")


# ==========================================
# SUMMARISER
# ==========================================

elif page == "Summariser":

    st.title("✨ Notes Summariser")

    st.write(
        "Get a shorter version of your uploaded lecture notes."
    )

    if st.session_state["note_content"]:

        st.success(
            f"Using: {st.session_state['uploaded_name']}"
        )

        if st.button(
            "✨ Summarise My Notes",
            use_container_width=True
        ):

            st.session_state["summary"] = summarize_notes(
                st.session_state["note_content"]
            )

        if st.session_state["summary"]:

            st.subheader("Your summary")

            with st.container(border=True):
                st.write(st.session_state["summary"])

            st.download_button(
                "📥 Download Summary",
                data=st.session_state["summary"],
                file_name="StudyMate_Summary.txt",
                mime="text/plain"
            )

    else:

        st.warning(
            "Please upload your notes in the Study Notes section first."
        )


# ==========================================
# PRACTICE QUIZZES
# ==========================================

elif page == "Practice Quizzes":

    st.title("📝 Practice Quizzes")

    st.write(
        "Challenge yourself and check how well you understand your notes."
    )

    if st.session_state["note_content"]:

        if st.button(
            "Generate My Quiz",
            use_container_width=True
        ):

            st.session_state["quiz_questions"] = generate_quiz(
                st.session_state["note_content"]
            )

            st.session_state["quiz_submitted"] = False
            st.session_state["quiz_score"] = None
            st.session_state["quiz_user_answers"] = []

        questions = st.session_state["quiz_questions"]

        if questions:

            with st.form("quiz_form"):

                answers = []

                for i, question in enumerate(questions):

                    st.markdown(f"**Question {i + 1}**")

                    st.write(question["question"])

                    answer = st.radio(
                        "Choose your answer:",
                        question["options"],
                        index=None,
                        key=f"quiz_answer_{i}"
                    )

                    answers.append(answer)

                    st.divider()

                submitted = st.form_submit_button(
                    "Submit My Answers",
                    use_container_width=True
                )

            if submitted:

                score = sum(
                    answers[i] == question["answer"]
                    for i, question in enumerate(questions)
                )

                st.session_state["quiz_score"] = score
                st.session_state["quiz_user_answers"] = answers
                st.session_state["quiz_submitted"] = True

            if st.session_state["quiz_submitted"]:

                score = st.session_state["quiz_score"]

                percentage = score / len(questions) * 100

                st.subheader("Your results")

                st.metric(
                    "Your score",
                    f"{score}/{len(questions)}"
                )

                st.progress(percentage / 100)

                st.write(
                    f"Your percentage: {percentage:.1f}%"
                )

                st.subheader("Answer review")

                for i, question in enumerate(questions):

                    user_answer = st.session_state[
                        "quiz_user_answers"
                    ][i]

                    if user_answer == question["answer"]:

                        st.success(
                            f"Question {i + 1}: Correct!"
                        )

                    else:

                        st.error(
                            f"Question {i + 1}: "
                            f"Correct answer: {question['answer']}"
                        )

                    with st.expander(
                        f"Understand question {i + 1}"
                    ):

                        st.write(
                            "Relevant information from your notes:"
                        )

                        st.write(question["explanation"])

        else:

            st.info(
                "Generate a quiz to begin. If no questions are "
                "created, try uploading more notes."
            )

    else:

        st.warning(
            "Upload your notes first in the Study Notes section."
        )


# ==========================================
# FLASHCARDS
# ==========================================

elif page == "Flashcards":

    st.title("🗂️ Flashcards")

    st.write(
        "Remember more by testing yourself before revealing each answer."
    )

    if st.session_state["note_content"]:

        if st.button(
            "Generate My Flashcards",
            use_container_width=True
        ):

            st.session_state["flashcards"] = generate_flashcards(
                st.session_state["note_content"]
            )

            st.session_state["flashcard_index"] = 0
            st.session_state["flashcard_revealed"] = False
            st.session_state["flashcard_ratings"] = {}

        cards = st.session_state["flashcards"]

        if cards:

            index = st.session_state["flashcard_index"]

            st.caption(
                f"CARD {index + 1} OF {len(cards)}"
            )

            st.progress((index + 1) / len(cards))

            with st.container(border=True):

                st.markdown(
                    '<div class="card-label">QUESTION</div>',
                    unsafe_allow_html=True
                )

                st.subheader(cards[index]["question"])

                if not st.session_state["flashcard_revealed"]:

                    if st.button(
                        "👀 Reveal Answer",
                        use_container_width=True
                    ):

                        st.session_state["flashcard_revealed"] = True
                        st.rerun()

                    st.caption(
                        "Think of your answer before revealing it."
                    )

                else:

                    st.divider()

                    st.markdown(
                        '<div class="card-label">ANSWER</div>',
                        unsafe_allow_html=True
                    )

                    st.success(cards[index]["answer"])

                    st.write("How well did you know this?")

                    easy_col, difficult_col = st.columns(2)

                    with easy_col:

                        if st.button(
                            "😊 Easy",
                            use_container_width=True
                        ):

                            st.session_state[
                                "flashcard_ratings"
                            ][index] = "Easy"

                            st.session_state["flashcard_index"] = min(
                                index + 1,
                                len(cards) - 1
                            )

                            st.session_state["flashcard_revealed"] = False
                            st.rerun()

                    with difficult_col:

                        if st.button(
                            "😓 Difficult",
                            use_container_width=True
                        ):

                            st.session_state[
                                "flashcard_ratings"
                            ][index] = "Difficult"

                            st.session_state["flashcard_index"] = min(
                                index + 1,
                                len(cards) - 1
                            )

                            st.session_state["flashcard_revealed"] = False
                            st.rerun()

            previous_col, next_col = st.columns(2)

            with previous_col:

                if st.button(
                    "← Previous",
                    disabled=index == 0,
                    use_container_width=True
                ):

                    st.session_state["flashcard_index"] -= 1
                    st.session_state["flashcard_revealed"] = False
                    st.rerun()

            with next_col:

                if st.button(
                    "Next →",
                    disabled=index == len(cards) - 1,
                    use_container_width=True
                ):

                    st.session_state["flashcard_index"] += 1
                    st.session_state["flashcard_revealed"] = False
                    st.rerun()

            ratings = st.session_state["flashcard_ratings"]

            easy_count = list(ratings.values()).count("Easy")
            difficult_count = list(ratings.values()).count("Difficult")

            st.subheader("Your review progress")

            col1, col2 = st.columns(2)

            col1.metric("Easy", easy_count)
            col2.metric("Difficult", difficult_count)

            if len(ratings) == len(cards):

                st.success(
                    "You've reviewed all your flashcards!"
                )

        else:

            st.info(
                "Click the button above to generate your flashcards."
            )

    else:

        st.warning(
            "Upload your notes first in the Study Notes section."
        )


# ==========================================
# STUDY PLANNER
# ==========================================

elif page == "Study Planner":

    st.title("📅 Study Planner")

    st.write(
        "Build your study timetable and keep track of your progress."
    )

    with st.form("study_planner_form"):

        courses = st.text_area(
            "Your courses (one course per line)",
            placeholder="Machine Learning\nPython\nDistributed Systems"
        )

        study_hours = st.number_input(
            "Study hours per day",
            min_value=1,
            max_value=12,
            value=2
        )

        start_date = st.date_input(
            "Start date",
            value=date.today()
        )

        end_date = st.date_input(
            "End date",
            value=date.today() + timedelta(days=6)
        )

        create_plan = st.form_submit_button(
            "✨ Create My Study Plan",
            use_container_width=True
        )

    if create_plan:

        if not courses.strip():

            st.warning(
                "Please enter at least one course."
            )

        elif end_date < start_date:

            st.warning(
                "End date cannot be before start date."
            )

        else:

            course_list = [
                course.strip()
                for course in courses.splitlines()
                if course.strip()
            ]

            days = (end_date - start_date).days + 1

            st.session_state["study_plan"] = []

            for day in range(days):

                study_date = start_date + timedelta(days=day)

                course = course_list[day % len(course_list)]

                st.session_state["study_plan"].append({
                    "date": study_date,
                    "course": course,
                    "hours": study_hours,
                    "completed": False
                })

            st.success(
                "Your study timetable is ready!"
            )

    plan = st.session_state["study_plan"]

    if plan:

        st.subheader("Your timetable")

        for i, session in enumerate(plan):

            with st.container(border=True):

                st.markdown(
                    f"**📚 {session['course']}**"
                )

                st.write(
                    f"📅 {session['date']}  ·  "
                    f"⏰ {session['hours']} hour(s)"
                )

                session["completed"] = st.checkbox(
                    "Mark as completed",
                    value=session["completed"],
                    key=f"study_done_{i}"
                )

        completed = sum(
            session["completed"] for session in plan
        )

        st.subheader("Your progress")

        st.progress(completed / len(plan))

        st.write(
            f"{completed} of {len(plan)} sessions completed."
        )


# ==========================================
# SMART STUDY ASSISTANT
# ==========================================

elif page == "Smart Study Assistant":

    st.title("🧠 Smart Study Assistant")

    st.write(
        "Get study help using the information in your uploaded notes."
    )

    if not st.session_state["note_content"]:

        st.warning(
            "Upload your lecture notes first in the Study Notes section."
        )

    else:

        st.success(
            f"Currently studying: {st.session_state['uploaded_name']}"
        )

        tab1, tab2, tab3, tab4 = st.tabs([
            "Ask My Notes",
            "Explain Simply",
            "Important Topics",
            "Study Suggestions"
        ])

        # ----------------------------------
        # ASK MY NOTES
        # ----------------------------------

        with tab1:

            st.subheader("Ask a question")

            st.caption(
                "Ask something covered in your uploaded lecture notes."
            )

            with st.form("assistant_question_form"):

                question = st.text_input(
                    "Your question",
                    placeholder="What is a distributed system?"
                )

                ask_button = st.form_submit_button(
                    "Find My Answer",
                    use_container_width=True
                )

            if ask_button:

                if question.strip():

                    response = answer_from_notes(
                        st.session_state["note_content"],
                        question
                    )

                    st.session_state["assistant_messages"].append({
                        "question": question,
                        "answer": response
                    })

                else:

                    st.warning(
                        "Please enter a question first."
                    )

            if st.session_state["assistant_messages"]:

                st.subheader("Your questions and answers")

                for message in reversed(
                    st.session_state["assistant_messages"]
                ):

                    with st.container(border=True):

                        st.markdown(
                            f"**You asked:** {message['question']}"
                        )

                        st.write(message["answer"])

                if st.button(
                    "Clear Question History"
                ):

                    st.session_state["assistant_messages"] = []
                    st.rerun()

        # ----------------------------------
        # EXPLAIN SIMPLY
        # ----------------------------------

        with tab2:

            st.subheader("Make a topic easier to understand")

            st.caption(
                "Enter a word or topic from your lecture notes."
            )

            topic = st.text_input(
                "Topic to explain",
                placeholder="Example: Middleware",
                key="simple_topic"
            )

            if st.button(
                "Explain This Topic",
                use_container_width=True
            ):

                if topic.strip():

                    explanation = explain_topic(
                        st.session_state["note_content"],
                        topic
                    )

                    st.markdown(
                        explanation
                    )

                else:

                    st.warning(
                        "Please enter a topic."
                    )

        # ----------------------------------
        # IMPORTANT TOPICS
        # ----------------------------------

        with tab3:

            st.subheader("Important topics in your notes")

            st.write(
                "These are the words that appear frequently "
                "in your uploaded material."
            )

            topics = find_important_topics(
                st.session_state["note_content"]
            )

            if topics:

                for index, (word, count) in enumerate(
                    topics, start=1
                ):

                    st.write(
                        f"**{index}. {word.title()}** — "
                        f"appears {count} times"
                    )

            else:

                st.info(
                    "There is not enough text to identify topics."
                )

        # ----------------------------------
        # STUDY SUGGESTIONS
        # ----------------------------------

        with tab4:

            st.subheader("Your study recommendations")

            st.write(
                "Use your quiz and flashcard results to decide "
                "what needs more revision."
            )

            suggestions = get_study_suggestions()

            for suggestion in suggestions:

                st.info(suggestion)

            if st.button(
                "Refresh Suggestions",
                use_container_width=True
            ):

                st.rerun()


# ==========================================
# FOOTER
# ==========================================

st.markdown(
    """
    <div class="main-footer">
        Made with ♡ for your learning journey.
    </div>
    """,
    unsafe_allow_html=True
)
