import speech_recognition as sr
import datetime
import time
import webbrowser
import os
import win32com.client
import requests
import sounddevice as sd
import scipy.io.wavfile as wav
import tempfile


# =========================================================
# VOICE ENGINE
# =========================================================

engine = win32com.client.Dispatch("SAPI.SpVoice")
engine.Rate = 1


def setup_voice():
    voices = engine.GetVoices()

    for i in range(voices.Count):
        voice = voices.Item(i)

        if "zira" in voice.GetDescription().lower():
            engine.Voice = voice
            return

    engine.Voice = voices.Item(0)


setup_voice()


def speak(text):
    print("Rin:", text)

    try:
        engine.Speak(str(text))
    except Exception as e:
        print("Speech error:", e)


# =========================================================
# SPEECH RECOGNITION
# =========================================================

listener = sr.Recognizer()

SAMPLE_RATE = 16000
RECORD_SECONDS = 5


def listen():

    temp_filename = None

    try:

        print("🎤 Listening...")

        # Record from microphone
        audio_data = sd.rec(
            int(RECORD_SECONDS * SAMPLE_RATE),
            samplerate=SAMPLE_RATE,
            channels=1,
            dtype="int16"
        )

        sd.wait()

        # Create temporary WAV file
        with tempfile.NamedTemporaryFile(
            suffix=".wav",
            delete=False
        ) as temp_file:

            temp_filename = temp_file.name

        # Save recording
        wav.write(
            temp_filename,
            SAMPLE_RATE,
            audio_data
        )

        # Read WAV file with SpeechRecognition
        with sr.AudioFile(temp_filename) as source:

            audio = listener.record(source)

        # Convert speech to text
        command = listener.recognize_google(audio)

        return command.lower()

    except sr.UnknownValueError:

        print("Could not understand audio")
        return ""

    except sr.RequestError as e:

        print("Google Speech Recognition error:", e)
        return ""

    except Exception as e:

        print("Mic error:", e)
        return ""

    finally:

        # Delete temporary audio file
        if temp_filename and os.path.exists(temp_filename):

            try:
                os.remove(temp_filename)
            except:
                pass


# =========================================================
# OLLAMA CHECK
# =========================================================

def check_ollama():

    try:

        res = requests.get(
            "http://localhost:11434",
            timeout=3
        )

        return res.status_code == 200

    except:

        return False


# =========================================================
# AI FUNCTION
# =========================================================

def ask_ai(q):

    if not check_ollama():

        return "Ollama is not running, please start it."

    try:

        response = requests.post(

            "http://localhost:11434/api/generate",

            json={
                "model": "qwen2:0.5b",

                "prompt":
                    "You are Rin, a smart female AI assistant.\n"
                    f"User: {q}\n"
                    "Rin:",

                "stream": False
            },

            timeout=60
        )

        data = response.json()

        if "response" in data:

            return data["response"].strip()

        return "I couldn't understand that."

    except requests.exceptions.ConnectionError:

        return "Cannot connect to Ollama."

    except Exception as e:

        print("AI error:", e)

        return "Something went wrong with AI."


# =========================================================
# START RIN
# =========================================================

speak("Rin is now online")


while True:

    command = listen()

    if not command:
        continue

    print("You:", command)


    # =====================================================
    # BASIC COMMANDS
    # =====================================================

    if "hello" in command:

        speak(
            "Hello, how can I help you master"
        )

   

    elif "time" in command:

        current_time = datetime.datetime.now().strftime("%H:%M")

        speak(
            "The time is " + current_time
        )

    elif "topper" in command:

        speak(
            "paulson is topper"
        )

    elif "musaveer" in command:

        speak(
            "he is lossing his hair"
        )


    elif "your name" in command:

        speak(
            "I am Rin, your assistant master"
        )


    elif "youtube" in command:

        speak("Opening YouTube")

        webbrowser.open(
            "https://youtube.com"
        )


    elif "google" in command:

        speak("Opening Google")

        webbrowser.open(
            "https://google.com"
        )

    elif "muthu" in command:

        speak(
            "muthu is gay"
        )


    elif "chrome" in command:

        speak("Opening Chrome")

        os.system("start chrome")


    elif "notepad" in command:

        speak("Opening Notepad")

        os.system("notepad")


    # =====================================================
    # EXIT
    # =====================================================

    elif "exit" in command or "stop" in command:

        speak("Goodbye master")

        break


    # =====================================================
    # AI MODE
    # =====================================================

    else:

        speak("Thinking...")

        reply = ask_ai(command)

        speak(reply)


    time.sleep(0.3)