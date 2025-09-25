
import win32com.client
speaker = win32com.client.Dispatch("SAPI.SpVoice")
l = ["Zeeshan" , "Hannan","Areesha","Saima","Tahir"]
for n in l:
    speaker.Speak(f"Hello {n}")
