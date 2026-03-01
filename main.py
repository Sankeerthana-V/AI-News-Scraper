import requests
from bs4 import BeautifulSoup
import pandas as pd

url = "https://news.google.com/rss/search?q=artificial+intelligence&hl=en-US&gl=US&ceid=US:en"

response = requests.get(url)
soup = BeautifulSoup(response.content, "xml")

items = soup.find_all("item")

news = []

for item in items[:5]:

    title = item.title.text
    link = item.link.text
    date = item.pubDate.text
    
    if item.find("source"):
        publisher = item.source.text
    else:
        publisher = "Not Found"

    news.append([title, publisher, date, link, ""])

df = pd.DataFrame(news, columns=[
    "Title",
    "Publisher",
    "Date & Time Published",
    "Public URL",
    "Summary of News in 50 words"
])

df.to_excel("AI_News.xlsx", index=False)

print("Excel file created.")
