import google.generativeai as genai

genai.configure(api_key="AIzaSyC7xRE8EE5i5_0Kn972ZasTIDhhGcmDQdc")
model = genai.GenerativeModel("gemini-1.5-flash")
response = model.generate_content("Explain how AI works")
print(response.text)