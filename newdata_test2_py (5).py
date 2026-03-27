import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from pptx import Presentation
from pptx.util import Inches
import pywhatkit as kit

# Load dataset
df = pd.read_csv('D:\\Electric_Vehicle_Population_Data.csv')

# Number of rows and columns
num_rows, num_cols = df.shape

# Type of dataset
dataset_type = df.dtypes

# Summary statistics
summary = df.describe()

# Plotting graphs
plt.figure(figsize=(10, 6))
df.hist()
plt.tight_layout()
plt.savefig('histogram.png')

plt.figure(figsize=(10, 6))
df.plot(kind='box')
plt.tight_layout()
plt.savefig('boxplot.png')

# Seaborn plot
plt.figure(figsize=(10, 6))
sns.heatmap(df.corr(), annot=True, cmap='coolwarm')
plt.tight_layout()
plt.savefig('seaborn_plot.png')

# Create a PowerPoint presentation
prs = Presentation()

# Title slide
slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Dataset Summary and Visualization"
subtitle.text = "Generated using Python"

# Summary slide
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Summary Statistics"
content = slide.placeholders[1]
content.text = f"Number of Rows: {num_rows}\nNumber of Columns: {num_cols}\n\n{summary}"

# Dataset type slide
slide_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Dataset Types"
content = slide.placeholders[1]
content.text = str(dataset_type)

# Histogram slide
slide_layout = prs.slide_layouts[5]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Histogram"
left = Inches(1)
top = Inches(1.5)
pic = slide.shapes.add_picture('histogram.png', left, top, height=Inches(4.5))

# Boxplot slide
slide_layout = prs.slide_layouts[5]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Boxplot"
left = Inches(1)
top = Inches(1.5)
pic = slide.shapes.add_picture('boxplot.png', left, top, height=Inches(4.5))

# Seaborn plot slide
slide_layout = prs.slide_layouts[5]
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Seaborn Heatmap"
left = Inches(1)
top = Inches(1.5)
pic = slide.shapes.add_picture('seaborn_plot.png', left, top, height=Inches(4.5))

# Save the presentation
pptx_path = 'dataset_summary100.pptx'
prs.save(pptx_path)
print("ok")
# WhatsApp number to send the message to
 #to_whatsapp_number = '+919039341404'

# URL of the uploaded presentation
 #media_url = 'https://drive.google.com/file/d/dataset_summary.pptx/view?usp=sharing'

# Sending the message
 #kit.sendwhats_image(to_whatsapp_number, "E:\ip project on python 3 sem csvtu utd\dataset_summary22.pptx", 'Here is the dataset summary and visualization presentation.')
 #print("Presentation sent successfully!")
