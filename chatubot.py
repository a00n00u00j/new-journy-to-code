import sounddevice as sd
from scipy.io import wavfile
import speech_recognition as sr
import win32com.client as wincl  # Swapped pyttsx3 for native Windows voice
import os

# 1. Initialize the built-in Windows Voice Speaker
# This connects directly to your Windows system volume
speaker = wincl.Dispatch("SAPI.SpVoice")

# 2. Chatbot Brain (Greetings + 10 GK Questions)
brain = {
    "hello": "Hi there! Ready to chat?",
    "hi": "Hey! What's up?",
    "what is the capital of india": "New Delhi.",
    "which planet is known as the red planet": "Mars.",
    "what is the powerhouse of the cell": "Mitochondria.",
    "how many bones are in the human body": "206 bones.",
    "who discovered gravity": "Sir Isaac Newton.",
    "which is the tallest mountain in the world": "Mount Everest.",
    "which is the largest ocean on earth": "The Pacific Ocean.",
    "what is the chemical formula of water": "H2O.",
    "who is the current ceo of google": "Sundar Pichai.",
    "what is the brain of the computer": "The CPU, which stands for Central Processing Unit."
}

def bot_reply(text):
    print("Bot:", text)
    speaker.Speak(text)  # Uses native Windows speech engine

bot_reply("System ready. I will record your voice automatically.")
recognizer = sr.Recognizer()

while True:
    print("\n--- Prepare to speak ---")
    bot_reply("Listening in 3, 2, 1...")
    
    # Settings for recording
    fs = 44100  # Sample rate
    seconds = 4  # Duration of recording
    
    print("🎤 SPEAK NOW...")
    # Record audio from your mic
    myrecording = sd.rec(int(seconds * fs), samplerate=fs, channels=1, dtype='int16')
    sd.wait()  # Wait until the 4 seconds are finished
    print("🛑 Recording finished. Processing...")
    
    # Save temporarily to a standard wav file
    wavfile.write('temp_voice.wav', fs, myrecording)
    
    # Pass the saved audio file to SpeechRecognition
    with sr.AudioFile('temp_voice.wav') as source:
        audio = recognizer.record(source)
        
    try:
        user_input = recognizer.recognize_google(audio).lower().strip()
        if user_input.endswith("?"):
            user_input = user_input[:-1].strip()
            
        print("You said:", user_input)
        
        if user_input == "exit":
            bot_reply("Goodbye!")
            break
            
        if user_input in brain:
            bot_reply(brain[user_input])
        else:
            bot_reply("I heard you, but that request isn't in my 10 question list.")
            
    except:
        print("System: (Could not understand the audio clearly. Let's try again.)")

# Clean up the audio file when done
if os.path.exists('temp_voice.wav'):
    os.remove('temp_voice.wav')