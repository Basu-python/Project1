import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt

st.title("AI Student Impact Dashboard")

df = pd.read_csv("ai_student_impact_dataset (1).csv")

col1, col2 = st.columns(2)

with col1:
    data = df.groupby("Major_Category")["Weekly_GenAI_Hours"].mean()

    fig, ax = plt.subplots(figsize=(5,3))
    data.plot(kind="bar", ax=ax)
    ax.set_title("AI Usage by Major")
    ax.set_ylabel("AI Hours")
    plt.xticks(rotation=30)
    plt.tight_layout()
    st.pyplot(fig)

with col2:
    fig, ax = plt.subplots(figsize=(5,3))
    ax.scatter(
        df["Weekly_GenAI_Hours"],
        df["Post_Semester_GPA"],
        alpha=0.3
    )
    ax.set_title("AI Usage vs GPA")
    ax.set_xlabel("AI Hours")
    ax.set_ylabel("GPA")
    st.pyplot(fig)

col1, col2 = st.columns(2)

with col1:
    fig, ax = plt.subplots(figsize=(5,3))
    ax.scatter(
        df["Weekly_GenAI_Hours"],
        df["Traditional_Study_Hours"],
        alpha=0.3
    )
    ax.set_title("AI Usage vs Study Hours")
    ax.set_xlabel("AI Hours")
    ax.set_ylabel("Study Hours")
    st.pyplot(fig)

with col2:
    data = df.groupby(
        "Perceived_AI_Dependency"
    )["Anxiety_Level_During_Exams"].mean()

    fig, ax = plt.subplots(figsize=(5,3))
    data.plot(kind="bar", ax=ax)
    ax.set_title("AI Dependency vs Anxiety")
    ax.set_ylabel("Anxiety")
    plt.xticks(rotation=0)
    plt.tight_layout()
    st.pyplot(fig)

data = df["Burnout_Risk_Level"].value_counts()

fig, ax = plt.subplots(figsize=(7,3))
data.plot(kind="bar", ax=ax)
ax.set_title("Burnout Risk")
ax.set_ylabel("Students")
plt.xticks(rotation=0)
plt.tight_layout()
st.pyplot(fig)