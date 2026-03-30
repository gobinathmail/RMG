# whisper_transcribe.py
from faster_whisper import WhisperModel
import os
import datetime

# --- CONFIGURATION ---
# The folder where your video files are located.
# Use a raw string (r"...") to handle backslashes correctly in Windows paths.
VIDEO_DIRECTORY = r"C:\Users\A463040\Videos\Screen Recordings" 

# Model size can be: "tiny", "base", "small", "medium", "large-v2"
# "base" is a good starting point. "medium" or "large-v2" are more accurate but slower.
MODEL_SIZE = "base"
# ---------------------

def select_video_file(directory_path):
    """Lists video files in a directory, sorted by date, and prompts the user to select one."""
    
    # Check if the directory exists
    if not os.path.isdir(directory_path):
        print(f"Error: Directory not found at '{directory_path}'")
        return None

    supported_formats = ('.mp4', '.mkv', '.mov', '.avi')
    video_files = []

    print(f"Searching for video files in '{directory_path}'...")
    
    # Get all files and their modification times
    for filename in os.listdir(directory_path):
        if filename.lower().endswith(supported_formats):
            full_path = os.path.join(directory_path, filename)
            # Get the modification time of the file
            mtime = os.path.getmtime(full_path)
            video_files.append((full_path, mtime))

    # Handle case where no video files are found
    if not video_files:
        print("No video files found in the specified directory.")
        return None

    # Sort files by modification time, newest first
    video_files.sort(key=lambda x: x[1], reverse=True)

    # Display the sorted list to the user
    print("\nPlease select a video file to transcribe:")
    for i, (path, mtime) in enumerate(video_files):
        # Format the modification date for display
        date_str = datetime.datetime.fromtimestamp(mtime).strftime('%Y-%m-%d %H:%M:%S')
        print(f"  {i + 1}: {os.path.basename(path)} (Modified: {date_str})")

    # Get user's choice
    while True:
        try:
            choice = int(input(f"\nEnter the number (1-{len(video_files)}): "))
            if 1 <= choice <= len(video_files):
                # Return the full path of the selected file
                return video_files[choice - 1][0]
            else:
                print("Invalid number. Please try again.")
        except ValueError:
            print("Invalid input. Please enter a number.")

def main():
    # Let the user select the video file
    video_file_path = select_video_file(VIDEO_DIRECTORY)

    # If no file was selected (or an error occurred), exit the script
    if video_file_path is None:
        input("\nPress Enter to exit.")
        return

    print("\n--------------------------------------------------")
    print(f"Loading Whisper model ('{MODEL_SIZE}')... This may take a moment.")
    
    try:
        # For CPU: device="cpu", compute_type="int8"
        # For GPU: device="cuda", compute_type="float16" (if you have a compatible NVIDIA GPU)
        model = WhisperModel(MODEL_SIZE, device="cpu", compute_type="int8")

        print(f"Transcribing '{os.path.basename(video_file_path)}'...")
        # The transcribe function automatically handles audio extraction from video files
        segments, info = model.transcribe(video_file_path, beam_size=5)

        print(f"\nDetected language: '{info.language}' with probability {info.language_probability:.2f}")
        print("--- Transcript ---")
        
        full_transcript = ""
        for segment in segments:
            # segment.text includes the transcribed text
            line = f"[{segment.start:0>7.2f}s -> {segment.end:0>7.2f}s] {segment.text.strip()}"
            print(line)
            full_transcript += segment.text + " "

        # --- SAVING THE TRANSCRIPT TO A TEXT FILE ---
        # Get the base name of the video file without its extension
        base_filename = os.path.splitext(os.path.basename(video_file_path))[0]
        # Create the output text file name
        output_txt_path = os.path.join(VIDEO_DIRECTORY, f"{base_filename}.txt")

        try:
            with open(output_txt_path, "w", encoding="utf-8") as f:
                f.write(full_transcript.strip())
            print("\n--- ✅ Success ---")
            print(f"Transcript saved to: '{output_txt_path}'")
        except IOError as e:
            print(f"\n--- ❌ Error ---")
            print(f"Could not save transcript file. Error: {e}")

    except Exception as e:
        print(f"\n--- ❌ An unexpected error occurred during transcription ---")
        print(f"Error: {e}")
    
    print("\nTranscription process complete.")
    input("Press Enter to exit.")

# This makes the script runnable
if __name__ == "__main__":
    main()