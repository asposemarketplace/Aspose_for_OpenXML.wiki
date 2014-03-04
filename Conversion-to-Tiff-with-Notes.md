TIFF is one of several widely used image formats that Aspose.Slides for .NET supports for converting a presentation with notes to images. You can also generate slide thumbnails in the Notes Slide view. Below are two code snippets that shows how to generate TIFF images of a presentation in Notes Slide view.

The **Save** method exposed by the **Presentation** Class can be used to convert the whole presentation in Notes Slide view to TIFF. You can also generate a slide thumbnail in Notes Slide view for individual slides.

```
 //Instantiate a Presentation object that represents a presentation file
            PresentationEx pres = new PresentationEx("Conversion.pptx");

            //Saving the presentation to TIFF notes
            pres.Save("Converted with Notes.tiff", SaveFormat.TiffNotes);
```

**Download**

* [Sample Code](https://github.com/asposemarketplace/Aspose_for_OpenXML/releases/download/6/Tiff.conversion.with.note.Aspose.Slides.zip)
