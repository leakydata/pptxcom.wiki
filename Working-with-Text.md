# The Microsoft Office Object Model (PowerPoint)
* ## [TextFrame object](TextFrame)
* ## TextRange object
  * ### TextRange.Characters method


The TextFrame object contains text and it's formatting data.

## HasTextFrame - Can the Shape object even hold text? 

MS Object Model Help Page: [HasTextFrame](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.shape.hastextframe)
Returns whether the specified shape has a text frame. Read-only.

Use the HasTextFrame property to determine if an object has a TextFrame.
```Python
PPT.ActiveWindow.Selection.ShapeRange.HasTextFrame 
```
This expression will return either an **msoTrue** or **msoFalse** constant value.  In this case **msoTrue** is equal to **-1**, which means the shape/object has a TextFrame, and **msoFalse** is equal to **0** if the shape does not have a TextFrame.


## TextFrame Object Hierarchy
* TextFrame
  * [TextRange](TextRange)

## TextRange
MSO Model Help Page [TextRange object](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange)

## Formatting Text

## Formatting Parts or Sections of Text Only

