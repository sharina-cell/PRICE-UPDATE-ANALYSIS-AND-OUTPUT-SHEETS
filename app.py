import streamlit as st

st.set_page_config(page_title="DBC Price Update", layout="wide")
st.title("DBC – Price Update")

marketplace = st.selectbox("Marketplace", ["Lazada", "Shopee", "TikTok", "Zalora"])
st.divider()

if marketplace == "Lazada":
    import lazada_page
    lazada_page.render()
elif marketplace == "Shopee":
    import shopee_page
    shopee_page.render()
elif marketplace == "TikTok":
    import tiktok_page
    tiktok_page.render()
else:
    import zalora_page
    zalora_page.render()
