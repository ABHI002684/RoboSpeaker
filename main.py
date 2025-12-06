import win32com.client as wincl

print("Welcome to RoboSpeaker")

speaker = wincl.Dispatch("SAPI.SpVoice")   # initialize once

while True:
    text = input("Enter what you want me to speak (or type 'exit'): ")

    if text.lower() == "exit":
        speaker.Speak("Goodbye, have a nice day!")
        break

    speaker.Speak(text)
