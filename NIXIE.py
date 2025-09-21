import speech_recognition as sr
import datetime
import wikipedia
import pywhatkit
import webbrowser
import os
import sounddevice as sd
import wavio
import win32com.client

# -------------- INITIAL SETUP (New & Reliable) ------------------

speaker = win32com.client.Dispatch("SAPI.SpVoice")
recognizer = sr.Recognizer()


# -------------- NIXIE SPEAK FUNCTION (New) ----------------
def speak(text):
    """Function to make NIXIE speak directly via Windows."""
    print(f"NIXIE: {text}")
    speaker.Speak(text)

# -------------- LISTEN TO USER ----------------------
def listen():
    """Listens for user's command via microphone and returns it as text."""
    with sr.Microphone() as source:
        print("🎤 Listening...")
        recognizer.adjust_for_ambient_noise(source, duration=1)
        audio = recognizer.listen(source)
    try:
        print("🔍 Recognizing...")
        command = recognizer.recognize_google(audio)
        command = command.lower()
        if "nixie" in command:
            command = command.replace("nixie", "").strip()
        print(f"User said: {command}")
        return command
    except sr.UnknownValueError:
       
        return ""
    except sr.RequestError:
        
        speak("Sorry, I'm having trouble connecting to the speech service.")
        return ""
    except Exception as e:
        print(f"An unexpected error occurred: {e}")
        return ""

# -------------- FEATURE FUNCTIONS --------------------
def tell_time():
    """Tells the current time."""
    time = datetime.datetime.now().strftime("%I:%M %p")
    speak(f"The current time is {time}")

def search_wikipedia(query):
    """Searches Wikipedia and reads a 2-sentence summary."""
    speak(f"Searching Wikipedia for {query}...")
    try:
        result = wikipedia.summary(query, sentences=2)
        speak(result)
    except Exception:
        speak(f"Sorry, I couldn't find any information on {query}.")

def open_website(url, name):
    """Opens a specified website."""
    speak(f"Opening {name}")
    webbrowser.open(url)

def play_song(song):
    """Plays a song on YouTube."""
    speak(f"Playing {song} on YouTube")
    pywhatkit.playonyt(song)

def record_audio(filename="recording.wav", duration=5, samplerate=44100):
    """Records audio from the microphone."""
    speak(f"Recording for {duration} seconds. Please start speaking.")
    try:
        recording = sd.rec(int(duration * samplerate), samplerate=samplerate, channels=2, dtype='int16')
        sd.wait()
        wavio.write(filename, recording, samplerate, sampwidth=2)
        speak(f"Recording saved as {filename}")
    except Exception as e:
        speak("Sorry, I encountered an error while recording.")
        print(f"Recording Error: {e}")

# -------------- MAIN LOOP ---------------------------
def run_nixie():
    """The main function to run the assistant."""
    speak("Hello! I am NIXIE, your personal assistant. How can I help you today?")
    while True:
        command = listen()
        if not command:
            continue

        if "time" in command:
            tell_time()
        
        elif "who is" in command or "what is" in command or "search for" in command:
            topic = command.replace("who is", "").replace("what is", "").replace("search for", "").strip()
            if topic:
                search_wikipedia(topic)
            else:
                speak("What would you like me to search for?")

        elif "open youtube" in command:
            open_website("https://www.youtube.com", "YouTube")

        elif "open google" in command:
            open_website("https://www.google.com", "Google")

        elif "play" in command:
            song = command.replace("play", "").strip()
            if song:
                play_song(song)
            else:
                speak("What song should I play?")

        elif "record" in command:
            duration = 5 
            words = command.split()
            if "for" in words and "seconds" in words:
                try:
                    for_index = words.index("for")
                    duration_word = words[for_index + 1]
                    if duration_word.isdigit():
                        duration = int(duration_word)
                except (ValueError, IndexError):
                    pass 
            record_audio(duration=duration)

        elif "exit" in command or "quit" in command or "stop" in command:
            speak("Goodbye! Have a great day.")
            break
        
        else:
            speak("Sorry, I didn't catch that. Could you please repeat?")

if __name__ == "__main__":
    run_nixie()