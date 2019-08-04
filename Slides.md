# Slides object
A collection of all the Slide objects in the specified presentation.

MSO Model Help Page: [Slides object](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.slides)

## Methods
* AddSlide
* FindBySlideID
* InsertFromFile
* Item
* Paste
* Range

## Properties
* Application
* Count
* Parent

# Slide object
Represents a slide. The Slides collection contains all the Slide objects in a presentation.

MSO Model Help Page: [Slide object](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.slide)

## Methods
* ApplyTemplate
* ApplyTemplate2
* ApplyTheme
* ApplyThemeColorScheme
* Copy
* Cut
* Delete
* Duplicate
* Export
* MoveTo
* MoveToSectionStart
* PublishSlides
* Select

## Properties
* Application
* Background
* BackgroundStyle
* ColorScheme
* Comments
* CustomerData
* CustomLayout
* Design
* DisplayMasterShapes
* FollowMasterBackground
* HasNotesPage
* HeadersFooters
* Hyperlinks

### Layout  
Returns or sets a [PpSlideLayout](https://github.com/leakydata/pptxcom/blob/master/docs/constants/PpSlideLayout.md) constant that represents the slide layout. Read/write.

MSO Model Help: [Slide.Layout property](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.slide.layout)  
  
```Python
# Get the constant value of a slide's layout
PPT.ActivePresentation.Slides(1).Layout # returns 32, which is the PpSlideLayout
```

* Master

### Name
When a slide is inserted into a presentation, Microsoft PowerPoint automatically assigns it a name in the form Slide n, where n is an integer that represents the order in which the slide was created in the presentation.

For example, the first slide inserted into a presentation is automatically named Slide1. If you copy a slide from one presentation to another, the slide loses the name it had in the first presentation and is automatically assigned a new name in the second presentation. A slide range must contain exactly one slide. Read/write String.

MSO Model Help: [Slide.Name property](https://docs.microsoft.com/en-us/office/vba/api/powerpoint.slide.name)  

```Python
# Get a slide's Name:
PPT.ActivePresentation.Slides(1).Name # returns 'Slide1'

# Change the slide's Name:
PPT.ActivePresentation.Slides(1).Name = "NewSlideName"
```

* NotesPage
* Parent
* PrintSteps
* sectionIndex
* Shapes
* SlideID
* SlideIndex
* SlideNumber
* SlideShowTransition
* Tags
* ThemeColorScheme
* TimeLine
