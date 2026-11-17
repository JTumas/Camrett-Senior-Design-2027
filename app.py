
import streamlit as st

st.set_page_config(
    page_title="Camrett Cart Audit",
    layout="wide"
)

st.title("Camrett Logistics - Cart Audit")
st.write("Upload a pick sheet to begin auditing.")

# Upload the pick sheet
pick_sheet = st.file_uploader(
    "Select a pick sheet image",
    type=["jpg", "jpeg", "png"]
)

if pick_sheet is not None:
    st.image(pick_sheet, caption="Uploaded Pick Sheet")
    st.success("Image uploaded successfully!")
    st.info("OCR functionality will be added next.")

# Example cart map
st.subheader("Cart Map - Example")

col1, col2, col3 = st.columns(3)

with col1:
    st.markdown("⬛ **L1: Matte Black**")

with col2:
    st.markdown("🔵 **L2: Glossy Black**")
    st.checkbox("Confirm L2 part was checked")

with col3:
    st.markdown("⚪ **L3: Chrome**")
