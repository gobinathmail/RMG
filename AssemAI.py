## Transcript the PRe Record Audi using Assembly AI https://www.assemblyai.com/dashboard
import assemblyai as aai

aai.settings.api_key = "7667fcde45a3415e9c1a823661bd9a92"

audio_file = r"C:\tools\Followup.mp4"


config = aai.TranscriptionConfig(
    summarization=True,
    summary_model="informative",
    summary_type="bullets"  # required if using summary_model
)

transcriber = aai.Transcriber(config=config)
transcript = transcriber.transcribe(audio_file)

print("\n--- Transcript ---\n")
print(transcript.text)

if transcript.summary:
    print("\n--- Summary ---\n")
    print(transcript.summary)
