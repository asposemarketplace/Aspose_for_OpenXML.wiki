**HTML** is one of several widely used format for exchanging data. **Aspose.Slides for .NET** provides support for converting a presentation to HTML. Below is code snippet that shows you how.

```
          //Instantiate a Presentation object that represents a presentation file
            PresentationEx pres = new PresentationEx("Conversion.ppt");

                HtmlOptions htmlOpt = new HtmlOptions();
                htmlOpt.HtmlFormatter = HtmlFormatter.CreateDocumentFormatter("", false);

                //Saving the presentation to HTML
                pres.Save("Converted.html", Aspose.Slides.Export.SaveFormat.Html, htmlOpt);


```

**Download**

* [Sample Code](https://github.com/asposemarketplace/Aspose_for_OpenXML/releases/download/6/Converting.to.HTML.Aspose.Slides.zip)
