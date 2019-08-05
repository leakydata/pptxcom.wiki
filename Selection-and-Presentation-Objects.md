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
# USe the 
PPT.ActivePresentation.Slides(1).Shapes(1).Name

# or with active_pres or open_pres
Pres..Slides(1).Shapes(1).Name
```

