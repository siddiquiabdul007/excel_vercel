import os
import urllib.request

font_urls = {
    "LiberationSans-Regular.ttf": "https://github.com/liberationfonts/liberation-fonts/raw/master/src/LiberationSans-Regular.ttf",
    "LiberationSans-Bold.ttf": "https://github.com/liberationfonts/liberation-fonts/raw/master/src/LiberationSans-Bold.ttf",
    "LiberationSans-Italic.ttf": "https://github.com/liberationfonts/liberation-fonts/raw/master/src/LiberationSans-Italic.ttf",
    "LiberationSans-BoldItalic.ttf": "https://github.com/liberationfonts/liberation-fonts/raw/master/src/LiberationSans-BoldItalic.ttf"
}

os.makedirs("fonts", exist_ok=True)

for name, url in font_urls.items():
    print(f"Downloading {name}...")
    try:
        urllib.request.urlretrieve(url, os.path.join("fonts", name))
        print(f"Downloaded {name} successfully.")
    except Exception as e:
        print(f"Failed to download {name}: {e}")
