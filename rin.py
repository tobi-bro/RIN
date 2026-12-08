import speech_recognition as sr
import datetime
import time
import webbrowser
import os
import win32com.client
import requests

# ---------------- VOICE ENGINE ----------------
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

# ---------------- SPEECH RECOGNITION ----------------
listener = sr.Recognizer()

def listen():
    try:
        with sr.Microphone() as source:
            print("🎤 Listening...")
            listener.adjust_for_ambient_noise(source, duration=0.5)
            audio = listener.listen(source, timeout=5, phrase_time_limit=6)

        command = listener.recognize_google(audio)
        return command.lower()

    except sr.WaitTimeoutError:
        return ""
    except sr.UnknownValueError:
        print("Could not understand audio")
        return ""
    except Exception as e:
        print("Mic error:", e)
        return ""

# ---------------- OLLAMA CHECK ----------------
def check_ollama():
    try:
        res = requests.get("http://localhost:11434", timeout=3)
        return res.status_code == 200
    except:
        return False

# ---------------- AI FUNCTION ----------------
def ask_ai(q):
    if not check_ollama():
        return "Ollama is not running, please start it."

    try:
        response = requests.post(
            "http://localhost:11434/api/generate",
            json={
                "model": "qwen2:0.5b",
                "prompt": f"You are Rin, a smart female AI assistant.\nUser: {q}\nRin:",
                "stream": False
            },
            timeout=60
        )

        data = response.json()

        if "response" in data:
            return data["response"].strip()
        else:
            return "I couldn't understand that."

    except requests.exceptions.ConnectionError:
        return "Cannot connect to Ollama."
    except Exception as e:
        print("AI error:", e)
        return "Something went wrong with AI."

# ---------------- START ----------------
speak("Rin is now online")

while True:
    command = listen()

    if not command:
        continue

    print("You:", command)

    # ---------- BASIC COMMANDS ----------
    if "hello" in command:
        speak("Hello, how can I help you master")

    elif "time" in command:
        current_time = datetime.datetime.now().strftime('%H:%M')
        speak("The time is " + current_time)

    elif "your name" in command:
        speak("I am Rin, your assistant master")

    elif "youtube" in command:
        speak("Opening YouTube")
        webbrowser.open("https://youtube.com")

    elif "google" in command:
        speak("Opening Google")
        webbrowser.open("https://google.com")

    elif "chrome" in command:
        speak("Opening Chrome")
        os.system("start chrome")

    elif "notepad" in command:
        speak("Opening Notepad")
        os.system("notepad")

    elif "exit" in command or "stop" in command:
        speak("Goodbye master")
        break

    # ---------- AI MODE ----------
    else:
        speak("Thinking...")
        reply = ask_ai(command)
        speak(reply)

    time.sleep(0.3)