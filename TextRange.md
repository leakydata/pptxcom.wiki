# TextRange object

MSO Model Help Page: [TextRange object (PowerPoint)](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange)

## Useful Methods
* TextRange.Words method
* TextRange.Characters method
* TextRange.ChangeCase method


### Words Method
Returns a TextRange object that represents the specified subset of text words.

MSO Model Help Page: [TextRange.Words method](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange.words)

**Syntax:** _expression_.Words( _Start_, _Length_ )

**Output the first 3 words of text in a TextFrame**
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Words(0,3).Text
```

### Characters Method
Returns a TextRange object that represents the specified subset of text characters. For information about counting or looping through the characters in a text range, see the TextRange object.

MSO Model Help Page: [TextRange.Characters method](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange.characters)

**Syntax:** _expression_.Characters( _Start_, _Length_ )

**Output the first 10 characters of text in a TextFrame object:**
starting at 0 and grabbing a length of 10 characters from that point on.
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(0,10).Text
```
**Change the first 5 characters of text in a string to bold:**
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(1, 5).Font.Bold = True
```
**Check if selected text characters are bold:**
* `-1` if they are all bold
* `-2` if they are all not bold

```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(1, 4).Font.Bold
```
**Change the color of the text:**
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.Characters(15, 25).Font.Color.RGB = rgb_to_hex((255, 127, 255))
```
### ChangeCase method
Changes the case of the specified text.

MSO Model Help Page: [TextRange.ChangeCase method](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.textrange.changecase)

**Syntax:** _expression_.ChangeCase( _Type_ )

**Change the case of the text:**
* `3` for uppercase
```Python
PPT.ActiveWindow.Selection.ShapeRange.TextFrame.TextRange.ChangeCase(3)
```
|Case Type|Case Integer Value|Description|
| ------------- |:-------------:| -----:|
|ppCaseSentence |1 	|Change to lowercase.|
|ppCaseLower 	|2 	|Change to lowercase.|
|ppCaseUpper 	|3 	|Change to uppercase.|
|ppCaseTitle 	|4 	|Change to title case.|
|ppCaseToggle 	|5 	|Toggle between upper and lower casing.|

