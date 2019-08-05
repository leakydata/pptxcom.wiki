## Selected Objects 

ActiveWindow.Selection

## Presentation Object

ActivePresentation


### Example:
Selected Shape Name:
```Python
PPT.ActiveWindow.Selection.ShapeRange.Name
```

Presentation Shape Name:
```Python
# Use the application object's ActivePresentation
PPT.ActivePresentation.Slides(1).Shapes(1).Name

# Or just retrieve the with presentation object active_pres or open_pres
Pres.Slides(1).Shapes(1).Name
```

