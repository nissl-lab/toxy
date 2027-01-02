using NUnit.Framework;
using NUnit.Framework.Legacy;
using System;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Toxy.Parsers;

namespace Toxy.Test
{
    [TestFixture]
    public class Word2007ParserTest
    {

        [Test]
        public void TestParseTextFromWord()
        {
            ParserContext context = new ParserContext(TestDataSample.GetWordPath("SampleDoc.docx"));
            ITextParser parser = ParserFactory.CreateText(context);
            string doc = parser.Parse();

            ClassicAssert.IsNotNull(doc);

            ClassicAssert.IsTrue(doc.Contains("I am a test document"));
            ClassicAssert.IsTrue(doc.Contains("This is page 1"));
            ClassicAssert.IsTrue(doc.Contains("I am Calibri (Body) in font size 11"));
            ClassicAssert.IsTrue(doc.Contains("This is page two"));
            ClassicAssert.IsTrue(doc.Contains("It’s Arial Black in 16 point"));
            ClassicAssert.IsTrue(doc.Contains("It’s also in blue"));
        }
        [Test]
        public void TestParseSimpleDocumentFromWord()
        {
            ParserContext context = new ParserContext(TestDataSample.GetWordPath("SampleDoc.docx"));
            IDocumentParser parser = ParserFactory.CreateDocument(context);
            ToxyDocument doc = parser.Parse();
            ClassicAssert.AreEqual(7,doc.Paragraphs.Count);
            ClassicAssert.AreEqual("I am a test document",doc.Paragraphs[0].Text);
            ClassicAssert.AreEqual("This is page 1", doc.Paragraphs[1].Text);
            ClassicAssert.AreEqual("I am Calibri (Body) in font size 11", doc.Paragraphs[2].Text);
            ClassicAssert.AreEqual("\n", doc.Paragraphs[3].Text);
            ClassicAssert.AreEqual("This is page two", doc.Paragraphs[4].Text);
            ClassicAssert.AreEqual("It’s Arial Black in 16 point", doc.Paragraphs[5].Text);
            ClassicAssert.AreEqual("It’s also in blue", doc.Paragraphs[6].Text);
        }
        [Test]
        public void TestParseDocumentWithTable()
        {
            ParserContext context = new ParserContext(TestDataSample.GetWordPath("simple-table.docx"));
            IDocumentParser parser = ParserFactory.CreateDocument(context);
            ToxyDocument doc = parser.Parse();
            ClassicAssert.AreEqual(8, doc.Paragraphs.Count);
            ClassicAssert.AreEqual("This is a Word document that was created using Word 97 – SR2.  It contains a paragraph, a table consisting of 2 rows and 3 columns and a final paragraph.", 
                doc.Paragraphs[0].Text);
            ClassicAssert.AreEqual("This text is below the table.", doc.Paragraphs[1].Text);
            ClassicAssert.AreEqual("Cell 1,1", doc.Paragraphs[2].Text);
            ClassicAssert.AreEqual("Cell 1,2", doc.Paragraphs[3].Text);
            ClassicAssert.AreEqual("Cell 1,3", doc.Paragraphs[4].Text);
            ClassicAssert.AreEqual("Cell 2,1", doc.Paragraphs[5].Text);
            ClassicAssert.AreEqual("Cell 2,2", doc.Paragraphs[6].Text);
            ClassicAssert.AreEqual("Cell 2,3", doc.Paragraphs[7].Text);
        }
        [Test]
        public void TestParseTableWithContentControls()
        {
            ParserContext context = new ParserContext(TestDataSample.GetWordPath("wrapped-table.docx"));
            ToxyDocument doc = ParserFactory.CreateDocument(context).Parse();
            string[] expected = { "Before the table", "After the table", "Plain 1,1", "Sdt cell 1,2", "Custom cell 1,3",
                "Sdt row 2,1", "Sdt row 2,2", "Custom row 3,1" };
            ClassicAssert.AreEqual(expected, doc.Paragraphs.ConvertAll(p => p.Text).ToArray());

            string text = ParserFactory.CreateText(context).Parse();
            StringAssert.Contains("Plain 1,1\tSdt cell 1,2\tCustom cell 1,3", text);
            StringAssert.Contains("Sdt row 2,1\tSdt row 2,2", text);
            StringAssert.Contains("Custom row 3,1", text);
        }

        [Test]
        public void TestParseNestedTable()
        {
            byte[] documentBytes = CreateNestedTableDocument();

            using (MemoryStream textStream = new MemoryStream(documentBytes))
            {
                string text = new Word2007TextParser(new ParserContext(textStream)).Parse();
                StringAssert.Contains("outer before\nnested 1,1\tnested 1,2\nnested 2,1\tnested 2,2\nouter after\touter sibling\nsecond row",
                    text);
            }

            using (MemoryStream documentStream = new MemoryStream(documentBytes))
            {
                ToxyDocument document = new Word2007DocumentParser(new ParserContext(documentStream)).Parse();
                string[] expected = { "outer before", "nested 1,1", "nested 1,2", "nested 2,1", "nested 2,2",
                    "outer after", "outer sibling", "second row" };
                ClassicAssert.AreEqual(expected, document.Paragraphs.ConvertAll(paragraph => paragraph.Text).ToArray());
            }
        }

        private static byte[] CreateNestedTableDocument()
        {
            using (MemoryStream stream = new MemoryStream())
            {
                using (WordprocessingDocument wordDocument =
                    WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                    mainPart.Document = new Document(new Body(
                        new Table(
                            new TableRow(
                                new TableCell(
                                    new Paragraph(new Run(new Text("outer before"))),
                                    new Table(
                                        new TableRow(
                                            new TableCell(new Paragraph(new Run(new Text("nested 1,1")))),
                                            new TableCell(new Paragraph(new Run(new Text("nested 1,2"))))),
                                        new TableRow(
                                            new TableCell(new Paragraph(new Run(new Text("nested 2,1")))),
                                            new TableCell(new Paragraph(new Run(new Text("nested 2,2")))))),
                                    new Paragraph(new Run(new Text("outer after")))),
                                new TableCell(new Paragraph(new Run(new Text("outer sibling"))))),
                            new TableRow(new TableCell(new Paragraph(new Run(new Text("second row"))))))));
                    mainPart.Document.Save();
                }
                return stream.ToArray();
            }
        }

        [Test]
        public void TestStreamForWordTextParser()
        {
            ParserContext context = new ParserContext(TestDataSample.GetFileStream("SampleDoc.docx", "Word"));
            var parser = ParserFactory.CreateText(context);
            var result = parser.Parse();
        }
        [Test]
        public void TestStreamForWordDocumentParser()
        {
            ParserContext context = new ParserContext(TestDataSample.GetFileStream("SampleDoc.docx", "Word"));
            var parser = ParserFactory.CreateDocument(context);
            var result = parser.Parse();
        }
    }
}
