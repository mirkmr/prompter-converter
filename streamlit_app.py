import streamlit as st
from io import BytesIO
from converter import create_presentation_from_docx

st.set_page_config(page_title="프롬프터 PPTX 변환기", layout="centered")

st.title("프롬프터 PPTX 변환기")

st.info("""
**💡 사용 방법 (수동 모드)**
- **줄바꿈**: 워드 파일에 입력한 줄바꿈이 그대로 적용됩니다.
- **페이지 넘김**: **빈 줄 (엔터 두 번)**을 넣으면 다음 슬라이드로 넘어갑니다.
""")

uploaded_file = st.file_uploader("DOCX 파일을 업로드하세요", type=["docx"])

if uploaded_file is not None:
    if st.button("PPTX로 변환하기"):
        with st.spinner('변환 중...'):
            try:
                # Create an output buffer
                output = BytesIO()
                
                # Run conversion
                create_presentation_from_docx(uploaded_file, output)
                
                # Reset buffer position
                output.seek(0)
                
                st.success("변환이 완료되었습니다!")
                
                # Create download button
                st.download_button(
                    label="PPTX 다운로드",
                    data=output,
                    file_name=f"prompter_{uploaded_file.name.replace('.docx', '.pptx')}",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
            except Exception as e:
                st.error(f"오류가 발생했습니다: {str(e)}")
