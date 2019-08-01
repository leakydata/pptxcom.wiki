# The Microsoft Office Object Model (PowerPoint)
* ## [TextFrame object](wiki/TextFrame)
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
* * TextRange

## TextRange
MSO Model Help Page [TextRange object](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange)

## Formatting Text

## Formatting Parts or Sections of Text Only

### Characters Method
MSO Model Help Page: [TextRange.Characters method](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange.characters)

**Syntax:** _expression_.Characters( _Start_, _Length_ )

Output the first 10 characters of text in a TextFrame object, starting at 0 and grabbing a length of 10 characters from that point on.
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(0,10).Text
```
Change the first 5 characters of text in a string to Bold
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(1, 5).Font.Bold = True
```
Check if selected text characters are Bold. -1 if they are all Bold & -2 if they are all not Bold
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(1, 4).Font.Bold
```
Change the color of the text
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(15, 25).Font.Color.RGB = rgb_to_hex((255, 127, 255))
```