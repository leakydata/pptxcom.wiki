Welcome to the pptxcom wiki!

**To begin working with PowerPoint using win32com, you need to declare a PowerPoint Application object:**
```Python
import win32com.client as win32
PPT = win32.GetActiveObject("PowerPoint.Application")
```

# Topics
* ## [Working with Text](wiki/Working-with-Text)

## Future Topics:
* Working with Shapes
* PowerPoint Object Model
* PyWin32 and Win32COM
* Reading Information from Presentations
* Adding Information to Presentations
* Editing Information in Presentations