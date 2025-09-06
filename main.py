import json
import requests
import win32com.client


city=input("Enter name of the city \n")

url=f"https://api.weatherapi.com/v1/current.json?key=f6368b1a33a94ccd915122125251708&q={city}"

# https://api.weatherapi.com/v1/current.json?key=f6368b1a33a94ccd915122125251708&q=delhi

response=requests.get(url)
# print(response.text)

wdic=json.loads(response.text)
w= wdic["current"]["temp_c"]

speaker = win32com.client.Dispatch("SAPI.SpVoice")
text = f"The current weather in {city} is {w} Celsius\n"
speaker.Speak(text)