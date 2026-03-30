import os
import google.generativeai as genai
import time

# --- CONFIGURATION (Choose ONE of the following methods) ---

# METHOD 1: Recommended for security (reads from an environment variable)
#GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY")

# METHOD 2: Simpler, but less secure (hardcode your key directly)
# If you use this, paste your new key and comment out the line above.
GOOGLE_API_KEY = "AIzaSyD_P29ce2KVchnPBrxnVgSyya3bZe_9ijc"

# Path to your local media file
LOCAL_MP4_FILE_PATH = r"C:\tools\SR.mp4"
# ---------------------

def transcribe_and_summarize_video(api_key, file_path):
    """
    Transcribes and summarizes a video file using the Gemini 1.5 Pro model.
    """
    print(f"Configuring Google AI with API key...")
    genai.configure(api_key=api_key)

    if not os.path.exists(file_path):
        print(f"Error: File not found at '{file_path}'")
        return

    print(f"Uploading file: {os.path.basename(file_path)}...")
    video_file = genai.upload_file(path=file_path)
    print(f"File upload complete. File URI: {video_file.uri}")

    # Wait for the file to be processed and ready.
    while video_file.state.name == "PROCESSING":
        print("Waiting for file to be processed...")
        time.sleep(10)
        video_file = genai.get_file(video_file.name)

    if video_file.state.name == "FAILED":
        raise ValueError(f"Video processing failed: {video_file.state.name}")

    print("File is ready. Generating content...")

    # Instantiate the Gemini 1.5 Pro model
    model = genai.GenerativeModel(model_name="models/gemini-1.5-pro-latest")

    # Craft the prompt to instruct the model
    prompt = """
    You are an expert meeting assistant. Your task is to analyze the provided video file.
    Please perform the following two actions:
    1. Transcribe the entire audio from the video accurately.
    2. After the transcription, create a concise summary of the meeting.

    Present the final output in the following format:

    --- Transcript ---
    [The full, detailed transcript of the meeting audio]

    --- Meeting Summary ---
    [A bulleted list summarizing the key decisions, action items, and main topics discussed]
    """

    # Send the prompt and the file to the model
    response = model.generate_content([prompt, video_file])

    # Clean up by deleting the file from Google's servers
    print("Processing complete. Deleting the file from the server...")
    genai.delete_file(video_file.name)
    print("File deleted.")

    return response.text


if __name__ == "__main__":
    if not GOOGLE_API_KEY:
        print("Error: GOOGLE_API_KEY is not set.")
        print("Please use Method 1 (environment variable) or Method 2 (hardcode) in the script.")
    else:
        try:
            full_output = transcribe_and_summarize_video(GOOGLE_API_KEY, LOCAL_MP4_FILE_PATH)
            if full_output:
                print("\n--- AI Generated Output ---")
                print(full_output)
        except Exception as e:
            print(f"\nAn error occurred: {e}")