# test_streamlit.py
import streamlit as st
st.set_page_config(page_title="TEST", layout="wide")
st.title("✅ Streamlit smoke test")
st.write("If you see this, Streamlit + browser are working.")
st.write("Try clicking the button:")
if st.button("Click me"):
    st.success("Button works — UI rendering is fine.")
