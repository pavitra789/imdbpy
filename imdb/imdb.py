# ==============================
# IMDb Top 250 Movie Scraper
# ==============================

# Import required libraries
from selenium import webdriver                 # Controls Chrome browser
from selenium.webdriver.common.by import By    # Helps find HTML elements
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import pandas as pd                            # For Excel file creation
import os                                      # To open Excel automatically


# ------------------------------
# Chrome Headless Setup
# ------------------------------
chrome_options = Options()

# Run browser in background (no window)
chrome_options.add_argument("--headless=new")

# Set window size (important for page loading)
chrome_options.add_argument("--window-size=1920,1080")

# Prevent IMDb blocking the bot
chrome_options.add_argument(
    "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/115 Safari/537.36"
)


# ------------------------------
# Start Chrome Driver
# ------------------------------
driver = webdriver.Chrome(options=chrome_options)


# ------------------------------
# Open IMDb Top 250 Page
# ------------------------------
url = "https://www.imdb.com/chart/top/"
driver.get(url)


# ------------------------------
# Wait until movies load
# ------------------------------
wait = WebDriverWait(driver, 30)

wait.until(
    EC.presence_of_all_elements_located(
        (By.CSS_SELECTOR, "li.ipc-metadata-list-summary-item")
    )
)


# Get all movie elements
movies = driver.find_elements(By.CSS_SELECTOR, "li.ipc-metadata-list-summary-item")

print("Movies Found:", len(movies))


# ------------------------------
# Extract movie data
# ------------------------------
data = []

for movie in movies[:250]:   # Ensure only top 250
    try:
        # Movie title
        title = movie.find_element(By.TAG_NAME, "h3").text

        # IMDb rating
        rating = movie.find_element(
            By.CSS_SELECTOR, "span.ipc-rating-star--rating"
        ).text

        # Metadata (year, duration etc.)
        metadata = movie.find_elements(
            By.CSS_SELECTOR, "span.cli-title-metadata-item"
        )

        year = metadata[0].text if len(metadata) > 0 else ""
        duration = metadata[1].text if len(metadata) > 1 else ""

        # Save movie data
        data.append([title, year, duration, rating])

    except Exception as e:
        print("Error:", e)


# Close browser
driver.quit()


# ------------------------------
# Convert to Excel File
# ------------------------------
df = pd.DataFrame(
    data,
    columns=["Title", "Year", "Duration", "Rating"]
)

file_name = "imdb_top_250_movies.xlsx"

# Save Excel file
df.to_excel(file_name, index=False)


# ------------------------------
# Print Success Message
# ------------------------------
print("✅ Scraping Completed Successfully!")
print("🎬 Total Movies:", len(data))
print("📊 Excel file created!")


# ------------------------------
# AUTO-OPEN EXCEL FILE
# ------------------------------
os.startfile(file_name)