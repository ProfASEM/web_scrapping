
# Import necessary libraries
import requests  # For making HTTP requests
from bs4 import BeautifulSoup  # For parsing HTML
import openpyxl  # For working with Excel files

# Step 1: Fetch the web page
url = "https://dersprogram.sabis.sakarya.edu.tr/Program/Birim/37128"
page = requests.get(url)

# Step 2: Parse the page content with BeautifulSoup
soup = BeautifulSoup(page.content, 'lxml')

# Step 3: Prepare lists to store extracted data
lessonsNames = []  # List to store course names
lectures = []      # List to store teacher names
classes = []       # List to store class locations
lecturesTimes = [] # List to store lecture times

# Step 4: Extract relevant HTML elements
Courses = soup.find_all('a', {'target': "_blank"})  # Course names
Teachers = soup.find_all('td', {'class': 'w-50'})    # Teacher names
The_lessons_place = soup.find_all('a', {'data-toggle': 'tooltip'})  # Class locations
The_time_of_lesson = soup.find_all('td', {'class': 'w-25'})         # Lecture times

# Step 5: Populate the lists with extracted text
for course in Courses:
  lessonsNames.append(course.text)

for teacher in Teachers:
  lectures.append(teacher.text)

for place in The_lessons_place:
  classes.append(place.text)

# The time cells alternate, so we take every odd index
for idx, time_cell in enumerate(The_time_of_lesson):
  if idx % 2 != 0:
    lecturesTimes.append(time_cell.text.strip())

# Step 6: Combine all data into a list of dictionaries
The_list_of_courses_and_details = []
for i in range(len(Courses)):
  The_list_of_courses_and_details.append({
    'Course': lessonsNames[i],
    'lecture': lectures[i],
    'class': classes[i],
    'Time': lecturesTimes[i]
  })

# Step 7: Load the Excel workbook
workbook = openpyxl.load_workbook("New Microsoft Excel Worksheet.xlsx")
sheet = workbook.active

# Step 8: Write the data to the Excel sheet
# Write course names in column 1
for idx, name in enumerate(lessonsNames):
  sheet.cell(row=1+idx, column=1, value=name)

# Write teacher names in column 2
for idx, teacher in enumerate(lectures):
  sheet.cell(row=1+idx, column=2, value=teacher)

# Write class locations in column 3
for idx, place in enumerate(classes):
  sheet.cell(row=1+idx, column=3, value=place)

# Save the updated Excel file
workbook.save('New Microsoft Excel Worksheet.xlsx')

# Step 9: Print the list of course details
print(The_list_of_courses_and_details)








