import win32com.client
import os

ppt_path = os.path.abspath("tests/ppt/comprehensive_test.pptx")
if os.path.exists(ppt_path):
    os.remove(ppt_path)

Application = win32com.client.Dispatch("PowerPoint.Application")
Application.Visible = True
Presentation = Application.Presentations.Add()

# Slide 1: Group and Picture
Slide1 = Presentation.Slides.Add(1, 12) # 12 = ppLayoutBlank
shp1 = Slide1.Shapes.AddShape(1, 100, 100, 100, 100) # msoShapeRectangle
shp1.TextFrame.TextRange.Text = "Rectangle in Group"
shp2 = Slide1.Shapes.AddShape(9, 250, 100, 100, 100) # msoShapeOval
shp2.TextFrame.TextRange.Text = "Oval in Group"

# Create Group
group_shape = Slide1.Shapes.Range(["Rectangle 1", "Oval 2"]).Group()
group_shape.Name = "MyTestGroup"

# Slide 2: Chart
Slide2 = Presentation.Slides.Add(2, 12)
# AddChart2(Style, XlChartType, Left, Top, Width, Height, NewLayout)
# xlColumnClustered = 51
try:
    chart_shape = Slide2.Shapes.AddChart2(-1, 51, 100, 100, 400, 300)
    chart_shape.Name = "MyTestChart"
except Exception as e:
    print("Chart add failed:", e)

# Save and Close
Presentation.SaveAs(ppt_path)
Presentation.Close()
Application.Quit()
print("Created comprehensive_test.pptx")
