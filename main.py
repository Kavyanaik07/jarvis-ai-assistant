import speech_recognition as sr
import webbrowser
import win32com.client
import musicLibrary
import requests
from dotenv import load_dotenv
from google import genai
from google.genai import types
import os
import time

# Load environment variables
load_dotenv()

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
NEWS_API_KEY = os.getenv("NEWS_API_KEY")

recognizer = sr.Recognizer()
recognizer.dynamic_energy_threshold = True
recognizer.pause_threshold = 0.8

newsapi = NEWS_API_KEY

client = genai.Client(
    api_key=GEMINI_API_KEY
)


def speak(text):
    """
    Uses Windows SAPI5 directly via pywin32 instead of pyttsx3.
    A fresh SpVoice COM object is created on every call, so there's
    no persistent engine/event-loop state that can desync.
    """
    print("Jarvis:", text)
    try:
        speaker = win32com.client.Dispatch("SAPI.SpVoice")
        speaker.Rate = 2        # -10 (slow) to 10 (fast), 0 = default
        speaker.Volume = 100    # 0 to 100
        speaker.Speak(text)
    except Exception as e:
        print("TTS failed:", e)


def listen_and_recognize(timeout=5, phrase_time_limit=6):
    """
    Listens once and returns recognized text, or None if it failed.
    Distinguishes 'didn't understand' from 'network/API error' so the
    caller can react appropriately instead of failing silently.
    """
    try:
        with sr.Microphone() as source:
            audio = recognizer.listen(
                source,
                timeout=timeout,
                phrase_time_limit=phrase_time_limit
            )

        text = recognizer.recognize_google(audio)
        return text

    except sr.WaitTimeoutError:
        print("Listening timed out (no speech detected).")
        return None

    except sr.UnknownValueError:
        print("Could not understand audio.")
        return None

    except sr.RequestError as e:
        print("Speech recognition API error:", e)
        speak("I'm having trouble reaching the speech service right now.")
        return None


def aiProcess(command):

    response = client.models.generate_content(
        model="gemini-2.5-flash-lite",
        config=types.GenerateContentConfig(
            system_instruction="You are Jarvis, a virtual assistant like Alexa. Give short responses."
        ),
        contents=command
    )

    return response.text


def processCommand(c):

    c_lower = c.lower().strip()

    if "open google" in c_lower:
        webbrowser.open("https://google.com")

    elif "open facebook" in c_lower:
        webbrowser.open("https://facebook.com")

    elif "open youtube" in c_lower:
        webbrowser.open("https://youtube.com")

    elif "open linkedin" in c_lower:
        webbrowser.open("https://linkedin.com")

    elif c_lower.startswith("play"):
        song_query = c_lower[len("play"):].strip()

        match = None
        for song_name in musicLibrary.music:
            if song_name.lower() == song_query:
                match = song_name
                break

        if match:
            webbrowser.open(musicLibrary.music[match])
            speak(f"Playing {match}")
        else:
            speak(f"Sorry, I couldn't find {song_query} in your music library.")

    elif "news" in c_lower:

        try:
            r = requests.get(
                f"https://newsapi.org/v2/top-headlines?country=in&apiKey={newsapi}",
                timeout=10
            )

            if r.status_code == 200:
                data = r.json()
                articles = data.get("articles", [])

                if not articles:
                    speak("No news articles found right now.")
                else:
                    for article in articles[:5]:
                        speak(article["title"])
            else:
                speak("Sorry, I couldn't fetch the news right now.")

        except requests.exceptions.RequestException:
            speak("Sorry, I couldn't connect to the news service.")

    else:
        output = aiProcess(c)
        speak(output)


if __name__ == "__main__":

    speak("Initializing Jarvis")

    with sr.Microphone() as source:
        print("Calibrating for ambient noise, please stay quiet...")
        recognizer.adjust_for_ambient_noise(source, duration=1.5)
        print(f"Calibration complete. Energy threshold set to {recognizer.energy_threshold:.0f}")

    speak("Ready")

    while True:

        print("Listening for wake word...")

        word = listen_and_recognize(timeout=5, phrase_time_limit=4)

        if word is None:
            continue

        print("---------------------")
        print("Google heard:", repr(word))
        print("---------------------")

        if "jarvis" in word.lower():

            speak("Yes")
            time.sleep(0.4)

            print("Jarvis Active, listening for command...")

            command = None
            attempts = 0
            max_attempts = 2

            while command is None and attempts < max_attempts:
                attempts += 1
                command = listen_and_recognize(timeout=6, phrase_time_limit=8)

                if command is None and attempts < max_attempts:
                    speak("Sorry, could you repeat that?")

            if command is None:
                speak("I still couldn't understand. Try again when you're ready.")
                continue

            print("Command:", command)
            processCommand(command)