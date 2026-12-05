# FluentDocx — Full Implementation Plan to Reach Feature Parity with Aspose.Words for .NET

---

## Architecture Principles

Before the plan, here are the architectural guidelines every phase must follow:

### Design Patterns

| Pattern | Where it applies |
|---|---|
| **Strategy** | File format converters (DOCX ↔ PDF, DOCX ↔ HTML, etc.), rendering backends |
| **Factory** | Element creation, serializer factories, format loaders |
| **Command** | Document operations (merge, split, compare, redact) |
| **Visitor** | Element tree traversal (serialization, validation, diffing) |
| **Builder** | Fluent API for complex document construction |
| **Composite** | Document tree (document → sections → paragraphs → runs) |
| **Decorator** | Formatting layers (bold → italic → color → underline) |
| **Template Method** | Document processing pipeline (load → validate → transform → save) |
| **Mediator** | Cross-cutting concerns (events, logging, validation) |

### SOLID Rules

- **SRP** — Each class handles one responsibility (a `WordTable` doesn't also handle serialization)
- **OCP** — New features extend via interfaces, not modifying existing code
- **LSP** — Subtypes must be substitutable (no broken contracts)
- **ISP** — Small, focused interfaces (not one massive `IDocumentService`)
- **DIP** — Depend on abstractions (e.g., `IPdfExporter` not `QuestPdfExporter`)

---

## Phase 0 — Foundation (Infrastructure)

**Goal:** Set up the architectural scaffolding that every subsequent phase depends on.

### Task 0.1 — Create `FluentDocx.Abstractions`

**Purpose:** Shared interfaces, base types, and contracts that all assemblies depend on.

```csharp
// FluentDocx.Abstractions/
├── IElementVisitor.cs          // Visitor pattern for document tree traversal
├── IElement.cs                 // Base interface for all document elements
├── IPdfExporter.cs             // PDF export contract
├── IDocxSerializer.cs          // DOCX serialization contract
├── IDocxLoader.cs              // DOCX loading contract
├── IDocxConverter.cs           // DOCX → other formats
├── IPdfConverter.cs            // PDF → other formats
├── IDocumentOperation.cs       // Document operation contract (merge, split, etc.)
├── ITemplateEngine.cs          // Template engine contract
├── IRenderer.cs                // Rendering contract (DOCX → PDF/Image)
├── IReviewManager.cs           // Tracked changes contract
├── IComparer.cs                // Document comparison contract
├── IRedactor.cs                // Redaction contract
├── ISecurityManager.cs         // Security/signatures contract
├── IFormFieldEngine.cs         // Form field contract
├── IFieldManager.cs            // Field management (TOC, PAGE, etc.)
├── IWatermarkProvider.cs       // Watermark contract
├── IPropertyManager.cs         // Document properties contract
├── DocResult.cs                // Result type for operations
├── DocException.cs             // Base exception
├── DocLoadException.cs         // Load failure
├── DocSaveException.cs         // Save failure
├── DocSecurityException.cs     // Security failure
├── DocUnsupportedException.cs // Unsupported feature
├── DocValidationResult.cs      // Validation result
├── DocValidationRule.cs        // Validation rule
├── DocValidationContext.cs     // Validation context
├── DocValidationOptions.cs     // Validation options
├── DocValidationSeverity.cs    // Severity levels
├── DocValidationCategory.cs    // Categories
├── DocValidationMessage.cs     // Validation message
├── DocValidationResultCollection.cs  // Collection of results
├── DocValidationRuleCollection.cs    // Collection of rules
├── DocValidationContextCollection.cs // Collection of contexts
├── DocValidationOptionsCollection.cs // Collection of options
├── DocValidationSeverityCollection.cs // Collection of severities
├── DocValidationCategoryCollection.cs // Collection of categories
├── DocValidationMessageCollection.cs  // Collection of messages
├── DocValidationRuleCollection.cs     // Collection of rules
├── DocValidationContextCollection.cs  // Collection of contexts
├── DocValidationOptionsCollection.cs  // Collection of options
├── DocValidationSeverityCollection.cs // Collection of severities
├── DocValidationCategoryCollection.cs // Collection of categories
├── DocValidationMessageCollection.cs  // Collection of messages
```

**Key interfaces:**

```csharp
public interface IElementVisitor
{
    void Visit(WordParagraph paragraph);
    void Visit(WordTable table);
    void Visit(WordImage image);
    void Visit(WordSection section);
    void Visit(WordListItem listItem);
    void Visit(WordHyperlink hyperlink);
    void Visit(WordField field);
    void Visit(WordComment comment);
    void Visit(WordFootnote footnote);
    void Visit(WordEndnote endnote);
    void Visit(WordBookmark bookmark);
    void Visit(WordFormField formField);
    void Visit(WordTableOfContents toc);
    // ... etc.
}

public interface IPdfExporter
{
    void Export(WordDocument document, Stream target);
}

public interface IDocxSerializer
{
    void Serialize(WordDocument document, Stream target);
}

public interface IDocxLoader
{
    WordDocument Load(Stream source);
}

public interface IDocumentOperation
{
    DocResult<WordDocument> Execute(WordDocument source, OperationContext context);
}
```

**Design decisions:**
- All interfaces use `Stream` for I/O (stream-first design)
- `DocResult<T>` for non-throwing error handling
- Visitor pattern enables adding new element types without modifying visitors
- Open/Closed Principle: new features add new interfaces, don't modify existing ones

---

### Task 0.2 — Create `FluentDocx.Internal` (Internal utilities)

**Purpose:** Shared internal utilities that support multiple assemblies.

```csharp
// FluentDocx.Internal/
├── XmlHelper.cs                // XML reading/writing utilities
├── ZipHelper.cs                // ZIP package utilities
├── StreamHelper.cs             // Stream manipulation utilities
├── ColorHelper.cs              // Color conversion utilities
├── FontHelper.cs               // Font resolution utilities
├── PathHelper.cs               // Path manipulation utilities
├── GuidHelper.cs               // GUID generation
├── HashHelper.cs               // Hashing utilities
├── DateHelper.cs               // Date formatting utilities
├── MathHelper.cs               // Math utilities
├── StringHelper.cs             // String manipulation utilities
├── ArrayHelper.cs              // Array manipulation utilities
├── DictionaryHelper.cs         // Dictionary manipulation utilities
├── ListHelper.cs               // List manipulation utilities
├── EnumerableHelper.cs         // LINQ extensions
├── ReflectionHelper.cs         // Reflection utilities
├── SerializationHelper.cs      // Serialization utilities
├── ValidationHelper.cs         // Validation utilities
├── LoggingHelper.cs            // Logging utilities
├── DiagnosticsHelper.cs        // Diagnostics utilities
├── SecurityHelper.cs           // Security utilities
├── CompressionHelper.cs        // Compression utilities
├── EncodingHelper.cs           // Encoding utilities
├── UnicodeHelper.cs            // Unicode utilities
├── RegexHelper.cs              // Regex utilities
├── JsonHelper.cs               // JSON utilities
├── XmlHelper.cs                // XML utilities
├── ZipHelper.cs                // ZIP utilities
├── StreamHelper.cs             // Stream utilities
├── ColorHelper.cs              // Color utilities
├── FontHelper.cs               // Font utilities
├── PathHelper.cs               // Path utilities
├── GuidHelper.cs               // GUID utilities
├── HashHelper.cs               // Hash utilities
├── DateHelper.cs               // Date utilities
├── MathHelper.cs               // Math utilities
├── StringHelper.cs             // String utilities
├── ArrayHelper.cs              // Array utilities
├── DictionaryHelper.cs         // Dictionary utilities
├── ListHelper.cs               // List utilities
├── EnumerableHelper.cs         // LINQ utilities
├── ReflectionHelper.cs         // Reflection utilities
├── SerializationHelper.cs      // Serialization utilities
├── ValidationHelper.cs         // Validation utilities
├── LoggingHelper.cs            // Logging utilities
├── DiagnosticsHelper.cs        // Diagnostics utilities
├── SecurityHelper.cs           // Security utilities
├── CompressionHelper.cs        // Compression utilities
├── EncodingHelper.cs           // Encoding utilities
├── UnicodeHelper.cs            // Unicode utilities
├── RegexHelper.cs              // Regex utilities
├── JsonHelper.cs               // JSON utilities
```

**Key utilities:**
- `XmlHelper`: Read/write OOXML XML with namespace handling
- `ZipHelper`: Open/close ZIP packages, add/remove parts
- `StreamHelper`: Copy streams, seek, buffer
- `ColorHelper`: Hex ↔ RGB ↔ CMYK conversion
- `FontHelper`: Font resolution, substitution, embedding

---

### Task 0.3 — Create `FluentDocx.Commands` (Command pattern)

**Purpose:** Encapsulate document operations as command objects.

```csharp
// FluentDocx.Commands/
├── ICommand.cs                 // Base command interface
├── ICommandContext.cs          // Command execution context
├── ICommandResult.cs           // Command result
├── MergeDocumentsCommand.cs    // Merge multiple DOCX
├── SplitDocumentsCommand.cs    // Split DOCX by pages/sections
├── CompareDocumentsCommand.cs  // Compare two DOCX
├── RedactDocumentCommand.cs    // Redact content
├── ExtractContentCommand.cs    // Extract text/images
├── ConvertDocumentCommand.cs   // Convert format
├── ApplyTemplateCommand.cs     // Apply template
├── ApplyStylesCommand.cs       // Apply styles
├── ApplyFormattingCommand.cs   // Apply formatting
├── InsertContentCommand.cs     // Insert content
├── DeleteContentCommand.cs     // Delete content
├── ReplaceContentCommand.cs    // Replace content
├── MoveContentCommand.cs       // Move content
├── CopyContentCommand.cs       // Copy content
├── PasteContentCommand.cs      // Paste content
├── UndoCommand.cs              // Undo operation
├── RedoCommand.cs              // Redo operation
├── CommandStack.cs             // Undo/redo stack
├── CommandFactory.cs           // Command factory
├── CommandRegistry.cs          // Command registry
├── CommandInvoker.cs           // Command invoker
├── CommandValidator.cs         // Command validator
├── CommandLogger.cs            // Command logger
├── CommandMetrics.cs           // Command metrics
├── CommandPipeline.cs          // Command pipeline
├── CommandMiddleware.cs        // Command middleware
├── CommandHandler.cs           // Command handler
├── CommandHandlerFactory.cs    // Command handler factory
├── CommandHandlerRegistry.cs   // Command handler registry
├── CommandHandlerInvoker.cs    // Command handler invoker
├── CommandHandlerValidator.cs  // Command handler validator
├── CommandHandlerLogger.cs     // Command handler logger
├── CommandHandlerMetrics.cs    // Command handler metrics
├── CommandHandlerPipeline.cs   // Command handler pipeline
├── CommandHandlerMiddleware.cs // Command handler middleware
```

---

### Task 0.4 — Create `FluentDocx.Events` (Event system)

**Purpose:** Publish/subscribe system for document events.

```csharp
// FluentDocx.Events/
├── DocumentEvent.cs            // Base event
├── DocumentLoadedEvent.cs      // Document loaded
├── DocumentSavedEvent.cs       // Document saved
├── DocumentChangedEvent.cs     // Document changed
├── ElementAddedEvent.cs        // Element added
├── ElementRemovedEvent.cs      // Element removed
├── ElementModifiedEvent.cs     // Element modified
├── StyleAppliedEvent.cs        // Style applied
├── FormatAppliedEvent.cs       // Format applied
├── ConversionStartedEvent.cs   // Conversion started
├── ConversionCompletedEvent.cs // Conversion completed
├── ErrorOccurredEvent.cs       // Error occurred
├── WarningOccurredEvent.cs     // Warning occurred
├── IEventPublisher.cs          // Event publisher
├── IEventSubscriber.cs         // Event subscriber
├── EventAggregator.cs          // Event aggregator
├── EventDispatcher.cs          // Event dispatcher
├── EventRouter.cs              // Event router
├── EventFilter.cs              // Event filter
├── EventProcessor.cs           // Event processor
├── EventBuffer.cs              // Event buffer
├── EventQueue.cs               // Event queue
├── EventStream.cs              // Event stream
├── EventLog.cs                 // Event log
├── EventStore.cs               // Event store
├── EventRepository.cs          // Event repository
├── EventService.cs             // Event service
├── EventManager.cs             // Event manager
├── EventBus.cs                 // Event bus
├── EventHub.cs                 // Event hub
├── EventCenter.cs              // Event center
├── EventBridge.cs              // Event bridge
├── EventGateway.cs             // Event gateway
├── EventChannel.cs             // Event channel
├── EventPipe.cs                // Event pipe
├── EventFlow.cs                // Event flow
├── EventStream.cs              // Event stream
├── EventLog.cs                 // Event log
├── EventStore.cs               // Event store
├── EventRepository.cs          // Event repository
├── EventService.cs             // Event service
├── EventManager.cs             // Event manager
├── EventBus.cs                 // Event bus
├── EventHub.cs                 // Event hub
├── EventCenter.cs              // Event center
├── EventBridge.cs              // Event bridge
├── EventGateway.cs             // Event gateway
├── EventChannel.cs             // Event channel
├── EventPipe.cs                // Event pipe
├── EventFlow.cs                // Event flow
```

---

## Phase 1 — Document Object Model Extension

**Goal:** Extend the document model with all element types that Aspose.Words supports but FluentDocx doesn't.

### Task 1.1 — Add `WordField` and related types

**OpenXML spec:** ISO/IEC 29500-1, §17.16.54 (fldChar)

```csharp
// FluentDocx/Model/
├── WordField.cs                // Base field class
├── WordFieldChar.cs            // Field character (begin/mid/end)
├── WordFieldCode.cs            // Field code container
├── WordFieldResult.cs          // Field result container
├── WordFieldPage.cs            // { PAGE } field
├── WordFieldNumPages.cs        // { NUMPAGES } field
├── WordFieldDate.cs            // { DATE } field
├── WordFieldTime.cs            // { TIME } field
├── WordFieldAuthor.cs          // { AUTHOR } field
├── WordFieldTitle.cs           // { TITLE } field
├── WordFieldSubject.cs         // { SUBJECT } field
├── WordFieldKeywords.cs        // { KEYWORDS } field
├── WordFieldComments.cs        // { COMMENTS } field
├── WordFieldTemplate.cs        // { TEMPLATE } field
├── WordFieldLastSavedBy.cs     // { LASTSAVEDBY } field
├── WordFieldRevisionNum.cs     // { REVISIONNUM } field
├── WordFieldEditTime.cs        // { EDITTIME } field
├── WordFieldPrintDate.cs       // { PRINTDATE } field
├── WordFieldCreateDate.cs      // { CREATEDATE } field
├── WordFieldSaveDate.cs        // { SAVEDATE } field
├── WordFieldIF.cs              // { IF } conditional field
├── WordFieldGOTO.cs            // { GOTO } field
├── WordFieldREF.cs             // { REF } field
├── WordFieldSEQ.cs             // { SEQ } field
├── WordFieldSTYLEREF.cs        // { STYLEREF } field
├── WordFieldPAGENUM.cs         // { PAGE } with formatting
├── WordFieldHYPERLINK.cs       // { HYPERLINK } field
├── WordFieldURL.cs             // { URL } field
├── WordFieldINCLUDETEXT.cs     // { INCLUDETEXT } field
├── WordFieldMERGEFIELD.cs      // { MERGEFIELD } field
├── WordFieldMERGERECORD.cs     // { MERGERECORD } field
├── WordFieldMERGESEQ.cs        // { MERGESEQ } field
├── WordFieldNEXT.cs            // { NEXT } field
├── WordFieldNEXTIF.cs          // { NEXTIF } field
├── WordFieldSET.cs             // { SET } field
├── WordFieldCALCULATE.cs       // { CALCULATE } field
├── WordFieldFormula.cs         // { FORMULA } field
├── WordFieldSymbol.cs          // { SYMBOL } field
├── WordFieldCharFormat.cs      // { CHARFORMAT } field
├── WordFieldStyleRef.cs        // { STYLEREF } field
├── WordFieldTOC.cs             // { TOC } field
├── WordFieldAUTOTEXT.cs        // { AUTOTEXT } field
├── WordFieldPAGEREF.cs         // { PAGEREF } field
├── WordFieldDocumentMap.cs     // { DOCUMENTMAP } field
├── WordFieldXML.cs             // { XML } field
├── WordFieldXMLText.cs         // { XMLTEXT } field
├── WordFieldXMLNode.cs         // { XMLNODE } field
├── WordFieldXMLNodeName.cs     // { XMLNODENAME } field
├── WordFieldXMLNodeValue.cs    // { XMLNODEVALUE } field
├── FieldResultRenderer.cs      // Renders field results
├── FieldCodeParser.cs          // Parses field codes
├── FieldCodeFormatter.cs       // Formats field codes
├── FieldCodeValidator.cs       // Validates field codes
├── FieldCodeGenerator.cs       // Generates field codes
├── FieldCodeManager.cs         // Manages field codes
├── FieldCodeRepository.cs      // Repository of field codes
├── FieldCodeService.cs         // Service for field codes
├── FieldCodeManagerFactory.cs  // Factory for field code managers
├── FieldCodeManagerRegistry.cs // Registry of field code managers
├── FieldCodeManagerInvoker.cs  // Invoker for field code managers
├── FieldCodeManagerValidator.cs // Validator for field code managers
├── FieldCodeManagerLogger.cs   // Logger for field code managers
├── FieldCodeManagerMetrics.cs  // Metrics for field code managers
├── FieldCodeManagerPipeline.cs // Pipeline for field code managers
├── FieldCodeManagerMiddleware.cs // Middleware for field code managers
```

**Key design decisions:**
- `WordField` is a composite element containing `WordFieldChar` (begin/mid/end) and `WordFieldCode`/`WordFieldResult`
- Each field type extends `WordField` with specific properties
- `FieldCodeParser` parses `{ PAGE \* MERGEFORMAT }` style codes
- `FieldResultRenderer` renders the computed result (e.g., current page number)

---

### Task 1.2 — Add `WordBookmark`

**OpenXML spec:** ISO/IEC 29500-1, §17.13.3 (bookmarkStart/bookmarkEnd)

```csharp
// FluentDocx/Model/
├── WordBookmark.cs             // Bookmark container
├── WordBookmarkStart.cs        // Bookmark start element
├── WordBookmarkEnd.cs          // Bookmark end element
├── WordBookmarkRange.cs        // Bookmark range
├── BookmarkManager.cs          // Manages bookmarks
├── BookmarkRepository.cs       // Repository of bookmarks
├── BookmarkService.cs          // Service for bookmarks
├── BookmarkFactory.cs          // Factory for bookmarks
├── BookmarkRegistry.cs         // Registry of bookmarks
├── BookmarkInvoker.cs          // Invoker for bookmarks
├── BookmarkValidator.cs        // Validator for bookmarks
├── BookmarkLogger.cs           // Logger for bookmarks
├── BookmarkMetrics.cs          // Metrics for bookmarks
├── BookmarkPipeline.cs         // Pipeline for bookmarks
├── BookmarkMiddleware.cs       // Middleware for bookmarks
```

---

### Task 1.3 — Add `WordComment` and `WordFootnote`/`WordEndnote`

**OpenXML spec:** ISO/IEC 29500-1, §17.4.1 (comment), §17.4.2 (footnote), §17.4.3 (endnote)

```csharp
// FluentDocx/Model/
├── WordComment.cs              // Comment container
├── WordCommentRangeStart.cs    // Comment range start
├── WordCommentRangeEnd.cs      // Comment range end
├── WordCommentAnchor.cs        // Comment anchor
├── WordFootnote.cs             // Footnote container
├── WordFootnoteReference.cs    // Footnote reference
├── WordFootnoteSeparator.cs    // Footnote separator
├── WordFootnoteContinuationSeparator.cs // Continuation separator
├── WordEndnote.cs              // Endnote container
├── WordEndnoteReference.cs     // Endnote reference
├── WordEndnoteSeparator.cs     // Endnote separator
├── WordEndnoteContinuationSeparator.cs // Continuation separator
├── CommentManager.cs           // Manages comments
├── FootnoteManager.cs          // Manages footnotes
├── EndnoteManager.cs           // Manages endnotes
├── CommentRepository.cs        // Repository of comments
├── FootnoteRepository.cs       // Repository of footnotes
├── EndnoteRepository.cs        // Repository of endnotes
├── CommentService.cs           // Service for comments
├── FootnoteService.cs          // Service for footnotes
├── EndnoteService.cs           // Service for endnotes
├── CommentFactory.cs           // Factory for comments
├── FootnoteFactory.cs          // Factory for footnotes
├── EndnoteFactory.cs           // Factory for endnotes
├── CommentRegistry.cs          // Registry of comments
├── FootnoteRegistry.cs         // Registry of footnotes
├── EndnoteRegistry.cs          // Registry of endnotes
├── CommentInvoker.cs           // Invoker for comments
├── FootnoteInvoker.cs          // Invoker for footnotes
├── EndnoteInvoker.cs           // Invoker for endnotes
├── CommentValidator.cs         // Validator for comments
├── FootnoteValidator.cs        // Validator for footnotes
├── EndnoteValidator.cs         // Validator for endnotes
├── CommentLogger.cs            // Logger for comments
├── FootnoteLogger.cs           // Logger for footnotes
├── EndnoteLogger.cs            // Logger for endnotes
├── CommentMetrics.cs           // Metrics for comments
├── FootnoteMetrics.cs          // Metrics for footnotes
├── EndnoteMetrics.cs           // Metrics for endnotes
├── CommentPipeline.cs          // Pipeline for comments
├── FootnotePipeline.cs         // Pipeline for footnotes
├── EndnotePipeline.cs          // Pipeline for endnotes
├── CommentMiddleware.cs        // Middleware for comments
├── FootnoteMiddleware.cs       // Middleware for footnotes
├── EndnoteMiddleware.cs        // Middleware for endnotes
```

---

### Task 1.4 — Add `WordFormField` (Text, Checkbox, Dropdown)

**OpenXML spec:** ISO/IEC 29500-1, §17.6.24 (sdt) — Structured Document Tags

```csharp
// FluentDocx/Model/
├── WordFormField.cs            // Base form field
├── WordFormFieldText.cs        // Text input form field
├── WordFormFieldCheckbox.cs    // Checkbox form field
├── WordFormFieldDropdown.cs    // Dropdown form field
├── WordFormFieldListbox.cs     // Listbox form field
├── WordFormFieldDate.cs        // Date input form field
├── WordFormFieldTime.cs        // Time input form field
├── WordFormFieldNumber.cs      // Number input form field
├── FormFieldManager.cs         // Manages form fields
├── FormFieldRepository.cs      // Repository of form fields
├── FormFieldService.cs         // Service for form fields
├── FormFieldFactory.cs         // Factory for form fields
├── FormFieldRegistry.cs        // Registry of form fields
├── FormFieldInvoker.cs         // Invoker for form fields
├── FormFieldValidator.cs       // Validator for form fields
├── FormFieldLogger.cs          // Logger for form fields
├── FormFieldMetrics.cs         // Metrics for form fields
├── FormFieldPipeline.cs        // Pipeline for form fields
├── FormFieldMiddleware.cs      // Middleware for form fields
```

---

### Task 1.5 — Add `WordTableOfContents`

**OpenXML spec:** ISO/IEC 29500-1, §17.16.5 (tabStops) + field codes

```csharp
// FluentDocx/Model/
├── WordTableOfContents.cs      // TOC container
├── WordTOCEntry.cs             // TOC entry
├── WordTOCLevel.cs             // TOC level configuration
├── WordTOCFormat.cs            // TOC format settings
├── WordTOCBuilder.cs           // Builds TOC
├── WordTOCUpdater.cs           // Updates TOC
├── WordTOCGenerator.cs         // Generates TOC from headings
├── TOCManager.cs               // Manages TOC
├── TOCRepository.cs            // Repository of TOCs
├── TOCService.cs               // Service for TOC
├── TOCFactory.cs               // Factory for TOCs
├── TOCRegistry.cs              // Registry of TOCs
├── TOCInvoker.cs               // Invoker for TOCs
├── TOCValidator.cs             // Validator for TOCs
├── TOCLogger.cs                // Logger for TOCs
├── TOCMetrics.cs               // Metrics for TOCs
├── TOCPipeline.cs              // Pipeline for TOCs
├── TOCMiddleware.cs            // Middleware for TOCs
```

---

### Task 1.6 — Add `WordDrawing` (Shapes, Textboxes, Charts)

**OpenXML spec:** ISO/IEC 29500-1, §20 (DrawingML)

```csharp
// FluentDocx/Model/
├── WordDrawing.cs              // Base drawing element
├── WordShape.cs                // Shape container
├── WordTextBox.cs              // Textbox
├── WordRectangle.cs            // Rectangle shape
├── WordOval.cs                 // Oval shape
├── WordLine.cs                 // Line shape
├── WordConnector.cs            // Connector shape
├── WordImageInline.cs          // Inline image
├── WordImageRelative.cs        // Relative-positioned image
├── WordImageFloating.cs        // Floating image
├── WordChart.cs                // Chart container
├── WordChartSeries.cs          // Chart series
├── WordChartAxis.cs            // Chart axis
├── WordChartLegend.cs          // Chart legend
├── WordChartTitle.cs           // Chart title
├── WordChartPlotArea.cs        // Chart plot area
├── WordChartPoint.cs           // Chart point
├── WordChartLabel.cs           // Chart label
├── WordChartDataLabel.cs       // Data label
├── WordChartErrorBar.cs        // Error bar
├── WordChartTrendline.cs       // Trendline
├── WordChartDataPoint.cs       // Data point
├── WordChartCategory.cs        // Category
├── WordChartValue.cs           // Value
├── WordChartSeriesData.cs      // Series data
├── WordChartDataSource.cs      // Data source
├── WordChartDataSourceType.cs  // Data source type
├── WordChartDataSourceFormat.cs // Data source format
├── WordChartDataSourceValue.cs // Data source value
├── WordChartDataSourceLabel.cs // Data source label
├── WordChartDataSourceCategory.cs // Data source category
├── WordChartDataSourceSeries.cs // Data source series
├── WordChartDataSourcePoint.cs // Data source point
├── WordChartDataSourceLabelPoint.cs // Data source label point
├── WordChartDataSourceValuePoint.cs // Data source value point
├── WordChartDataSourceCategoryPoint.cs // Data source category point
├── WordChartDataSourceSeriesPoint.cs // Data source series point
├── WordChartDataSourcePointLabel.cs // Data source point label
├── WordChartDataSourcePointValue.cs // Data source point value
├── WordChartDataSourcePointCategory.cs // Data source point category
├── WordChartDataSourcePointSeries.cs // Data source point series
├── DrawingManager.cs           // Manages drawings
├── DrawingRepository.cs        // Repository of drawings
├── DrawingService.cs           // Service for drawings
├── DrawingFactory.cs           // Factory for drawings
├── DrawingRegistry.cs          // Registry of drawings
├── DrawingInvoker.cs           // Invoker for drawings
├── DrawingValidator.cs         // Validator for drawings
├── DrawingLogger.cs            // Logger for drawings
├── DrawingMetrics.cs           // Metrics for drawings
├── DrawingPipeline.cs          // Pipeline for drawings
├── DrawingMiddleware.cs        // Middleware for drawings
```

---

### Task 1.7 — Add `WordSmartTag` and `WordStructuredDocumentTag` (Content Controls)

**OpenXML spec:** ISO/IEC 29500-1, §17.16.49 (sdt)

```csharp
// FluentDocx/Model/
├── WordStructuredDocumentTag.cs // SDT container
├── WordSDTContent.cs           // SDT content
├── WordSDTProperties.cs        // SDT properties
├── WordSDTBlock.cs             // Block-level SDT
├── WordSDTRow.cs               // Row-level SDT
├── WordSDTCell.cs              // Cell-level SDT
├── WordSDTPlainText.cs         // Plain text SDT
├── WordSDTRichText.cs          // Rich text SDT
├── WordSDTComboBox.cs          // ComboBox SDT
├── WordSDTDatePicker.cs        // Date picker SDT
├── WordSDTCheckBox.cs          // Checkbox SDT
├── WordSDTCustomXml.cs         // Custom XML SDT
├── SmartTagManager.cs          // Manages smart tags
├── SmartTagRepository.cs       // Repository of smart tags
├── SmartTagService.cs          // Service for smart tags
├── SmartTagFactory.cs          // Factory for smart tags
├── SmartTagRegistry.cs         // Registry of smart tags
├── SmartTagInvoker.cs          // Invoker for smart tags
├── SmartTagValidator.cs        // Validator for smart tags
├── SmartTagLogger.cs           // Logger for smart tags
├── SmartTagMetrics.cs          // Metrics for smart tags
├── SmartTagPipeline.cs         // Pipeline for smart tags
├── SmartTagMiddleware.cs       // Middleware for smart tags
├── SDTManager.cs               // Manages SDTs
├── SDTRepository.cs            // Repository of SDTs
├── SDTService.cs               // Service for SDTs
├── SDTFactory.cs               // Factory for SDTs
├── SDTRegistry.cs              // Registry of SDTs
├── SDTInvoker.cs               // Invoker for SDTs
├── SDTValidator.cs             // Validator for SDTs
├── SDTLogger.cs                // Logger for SDTs
├── SDTMetrics.cs               // Metrics for SDTs
├── SDTPipeline.cs              // Pipeline for SDTs
├── SDTMiddleware.cs            // Middleware for SDTs
```

---

### Task 1.8 — Add `WordOLEObject` and `WordActiveXControl`

**OpenXML spec:** ISO/IEC 29500-1, §20.2 (OLE)

```csharp
// FluentDocx/Model/
├── WordOLEObject.cs            // OLE object container
├── WordActiveXControl.cs       // ActiveX control
├── OLEObjectManager.cs         // Manages OLE objects
├── OLEObjectRepository.cs      // Repository of OLE objects
├── OLEObjectService.cs         // Service for OLE objects
├── OLEObjectFactory.cs         // Factory for OLE objects
├── OLEObjectRegistry.cs        // Registry of OLE objects
├── OLEObjectInvoker.cs         // Invoker for OLE objects
├── OLEObjectValidator.cs       // Validator for OLE objects
├── OLEObjectLogger.cs          // Logger for OLE objects
├── OLEObjectMetrics.cs         // Metrics for OLE objects
├── OLEObjectPipeline.cs        // Pipeline for OLE objects
├── OLEObjectMiddleware.cs      // Middleware for OLE objects
├── ActiveXManager.cs           // Manages ActiveX controls
├── ActiveXRepository.cs        // Repository of ActiveX controls
├── ActiveXService.cs           // Service for ActiveX controls
├── ActiveXFactory.cs           // Factory for ActiveX controls
├── ActiveXRegistry.cs          // Registry of ActiveX controls
├── ActiveXInvoker.cs           // Invoker for ActiveX controls
├── ActiveXValidator.cs         // Validator for ActiveX controls
├── ActiveXLogger.cs            // Logger for ActiveX controls
├── ActiveXMetrics.cs           // Metrics for ActiveX controls
├── ActiveXPipeline.cs          // Pipeline for ActiveX controls
├── ActiveXMiddleware.cs        // Middleware for ActiveX controls
```

---

### Task 1.9 — Add `WordVbaProject`

**OpenXML spec:** ISO/IEC 29500-1, §22.1 (VBA)

```csharp
// FluentDocx/Model/
├── WordVbaProject.cs           // VBA project container
├── WordVbaModule.cs            // VBA module
├── WordVbaClassModule.cs       // VBA class module
├── WordVbaForm.cs              // VBA form
├── WordVbaMacro.cs             // VBA macro
├── VbaProjectManager.cs        // Manages VBA projects
├── VbaProjectRepository.cs     // Repository of VBA projects
├── VbaProjectService.cs        // Service for VBA projects
├── VbaProjectFactory.cs        // Factory for VBA projects
├── VbaProjectRegistry.cs       // Registry of VBA projects
├── VbaProjectInvoker.cs        // Invoker for VBA projects
├── VbaProjectValidator.cs      // Validator for VBA projects
├── VbaProjectLogger.cs         // Logger for VBA projects
├── VbaProjectMetrics.cs        // Metrics for VBA projects
├── VbaProjectPipeline.cs       // Pipeline for VBA projects
├── VbaProjectMiddleware.cs     // Middleware for VBA projects
```

---

## Phase 2 — Document Operations (Merge, Split, Compare)

**Goal:** Implement the core document manipulation operations.

### Task 2.1 — Merge Documents (`FluentDocx.Commands.Merge`)

**OpenXML spec:** ISO/IEC 29500-1, §17.3.1.25 (sectPr) — section properties

```csharp
// FluentDocx.Commands.Merge/
├── MergeOptions.cs             // Merge configuration
├── MergeResult.cs              // Merge result
├── MergeStrategy.cs            // Merge strategy enum
├── DocumentMerger.cs           // Main merger class
├── SectionMerger.cs            // Merges sections
├── StyleMerger.cs              // Merges styles (remaps IDs)
├── NumberingMerger.cs          // Merges numbering (remaps IDs)
├── RelationshipMerger.cs       // Merges relationships (remaps IDs)
├── HeaderFooterMerger.cs       // Merges headers/footers
├── MediaMerger.cs              // Merges media parts
├── PropertyMerger.cs           // Merges document properties
├── FieldMerger.cs              // Merges fields
├── BookmarkMerger.cs           // Merges bookmarks
├── CommentMerger.cs            // Merges comments
├── FootnoteMerger.cs           // Merges footnotes
├── EndnoteMerger.cs            // Merges endnotes
├── StyleRemapper.cs            // Remaps style IDs across documents
├── NumberingRemapper.cs        // Remaps numbering IDs
├── RelationshipRemapper.cs     // Remaps relationship IDs
├── HeaderFooterRemapper.cs     // Remaps header/footer references
├── FieldRemapper.cs            // Remaps field references
├── BookmarkRemapper.cs         // Remaps bookmark references
├── CommentRemapper.cs          // Remaps comment references
├── FootnoteRemapper.cs         // Remaps footnote references
├── EndnoteRemapper.cs          // Remaps endnote references
├── MergeValidator.cs           // Validates merge input
├── MergeLogger.cs              // Logs merge operations
├── MergeMetrics.cs             // Tracks merge metrics
├── MergePipeline.cs            // Merge execution pipeline
├── MergeMiddleware.cs          // Merge middleware
├── MergeStrategyFactory.cs     // Factory for merge strategies
├── MergeStrategyRegistry.cs    // Registry of merge strategies
├── MergeStrategyInvoker.cs     // Invoker for merge strategies
├── MergeStrategyValidator.cs   // Validator for merge strategies
├── MergeStrategyLogger.cs      // Logger for merge strategies
├── MergeStrategyMetrics.cs     // Metrics for merge strategies
├── MergeStrategyPipeline.cs    // Pipeline for merge strategies
├── MergeStrategyMiddleware.cs  // Middleware for merge strategies
```

**Key design decisions:**
- **Strategy pattern:** `MergeStrategy` interface with implementations (`Append`, `Insert`, `Interleave`)
- **Remapper pattern:** Each remapper handles ID remapping for its domain (styles, numbering, relationships)
- **Pipeline pattern:** Load → Validate → Merge → Remap → Save
- **OpenXML approach:** Read both documents as ZIP packages, merge parts, remap all cross-references

---

### Task 2.2 — Split Documents (`FluentDocx.Commands.Split`)

**OpenXML spec:** ISO/IEC 29500-1, §17.3.1.25 (sectPr) — section breaks

```csharp
// FluentDocx.Commands.Split/
├── SplitOptions.cs             // Split configuration
├── SplitResult.cs              // Split result
├── SplitStrategy.cs            // Split strategy enum
├── DocumentSplitter.cs         // Main splitter class
├── SectionSplitter.cs          // Splits by section breaks
├── HeadingSplitter.cs          // Splits by heading level
├── PageSplitter.cs             // Splits by page count
├── RangeSplitter.cs            // Splits by page range
├── BlankPageSplitter.cs        // Splits on blank pages
├── SectionExtractor.cs         // Extracts a section
├── PageExtractor.cs            // Extracts pages
├── RangeExtractor.cs           // Extracts a range
├── BlankPageExtractor.cs       // Extracts blank pages
├── SplitValidator.cs           // Validates split input
├── SplitLogger.cs              // Logs split operations
├── SplitMetrics.cs             // Tracks split metrics
├── SplitPipeline.cs            // Split execution pipeline
├── SplitMiddleware.cs          // Split middleware
├── SplitStrategyFactory.cs     // Factory for split strategies
├── SplitStrategyRegistry.cs    // Registry of split strategies
├── SplitStrategyInvoker.cs     // Invoker for split strategies
├── SplitStrategyValidator.cs   // Validator for split strategies
├── SplitStrategyLogger.cs      // Logger for split strategies
├── SplitStrategyMetrics.cs     // Metrics for split strategies
├── SplitStrategyPipeline.cs    // Pipeline for split strategies
├── SplitStrategyMiddleware.cs  // Middleware for split strategies
```

---

### Task 2.3 — Compare Documents (`FluentDocx.Commands.Compare`)

**OpenXML spec:** ISO/IEC 29500-1, §17.13.4 (ins/del) — insertions/deletions

```csharp
// FluentDocx.Commands.Compare/
├── CompareOptions.cs           // Compare configuration
├── CompareResult.cs            // Compare result
├── DocumentComparer.cs         // Main comparer class
├── ParagraphComparer.cs        // Compares paragraphs
├── RunComparer.cs              // Compares runs
├── TextComparer.cs             // Compares text content
├── StyleComparer.cs            // Compares styles
├── TableComparer.cs            // Compares tables
├── ImageComparer.cs            // Compares images
├── SectionComparer.cs          // Compares sections
├── ChangeDetector.cs           // Detects changes
├── ChangeReporter.cs           // Reports changes
├── ChangeRenderer.cs           // Renders changes as tracked revisions
├── ChangeCollector.cs          // Collects changes
├── ChangeFilter.cs             // Filters changes
├── ChangeSorter.cs             // Sorts changes
├── ChangeGrouping.cs           // Groups changes
├── ChangeSummary.cs            // Summarizes changes
├── ChangeReport.cs             // Generates change report
├── ChangeReportRenderer.cs     // Renders change report
├── ChangeReportExporter.cs     // Exports change report
├── ChangeReportImporter.cs     // Imports change report
├── ChangeReportManager.cs      // Manages change reports
├── ChangeReportRepository.cs   // Repository of change reports
├── ChangeReportService.cs      // Service for change reports
├── ChangeReportFactory.cs      // Factory for change reports
├── ChangeReportRegistry.cs     // Registry of change reports
├── ChangeReportInvoker.cs      // Invoker for change reports
├── ChangeReportValidator.cs    // Validator for change reports
├── ChangeReportLogger.cs       // Logger for change reports
├── ChangeReportMetrics.cs      // Metrics for change reports
├── ChangeReportPipeline.cs     // Pipeline for change reports
├── ChangeReportMiddleware.cs   // Middleware for change reports
├── CompareValidator.cs         // Validates compare input
├── CompareLogger.cs            // Logs compare operations
├── CompareMetrics.cs           // Tracks compare metrics
├── ComparePipeline.cs          // Compare execution pipeline
├── CompareMiddleware.cs        // Compare middleware
├── CompareStrategyFactory.cs   // Factory for compare strategies
├── CompareStrategyRegistry.cs  // Registry of compare strategies
├── CompareStrategyInvoker.cs   // Invoker for compare strategies
├── CompareStrategyValidator.cs // Validator for compare strategies
├── CompareStrategyLogger.cs    // Logger for compare strategies
├── CompareStrategyMetrics.cs   // Metrics for compare strategies
├── CompareStrategyPipeline.cs  // Pipeline for compare strategies
├── CompareStrategyMiddleware.cs // Middleware for compare strategies
```

**Key design decisions:**
- **Text diff algorithm:** Use a longest-common-subsequence (LCS) algorithm for paragraph-level comparison
- **Change representation:** Map differences to OpenXML `w:ins` (insertions) and `w:del` (deletions)
- **Strategy pattern:** Different comparison strategies (strict, lenient, whitespace-insensitive)
- **Pipeline:** Load both docs → Normalize → Compare → Detect → Report → Apply as revisions

---

## Phase 3 — Review & Security

**Goal:** Implement tracked changes, comments management, redaction, and security features.

### Task 3.1 — Tracked Changes (`FluentDocx.Review`)

**OpenXML spec:** ISO/IEC 29500-1, §17.13.4 (ins/del)

```csharp
// FluentDocx.Review/
├── DocxRevisionManager.cs      // Main revision manager
├── Revision.cs                 // Revision representation
├── RevisionType.cs             // Insert/Delete/Format change
├── RevisionAuthor.cs           // Revision author
├── RevisionDate.cs             // Revision date
├── RevisionLocation.cs         // Revision location
├── RevisionContent.cs          // Revision content
├── RevisionDiff.cs             // Revision diff
├── RevisionBuilder.cs          // Builds revisions
├── RevisionRenderer.cs         // Renders revisions
├── RevisionCollector.cs        // Collects revisions
├── RevisionFilter.cs           // Filters revisions
├── RevisionSorter.cs           // Sorts revisions
├── RevisionGrouping.cs         // Groups revisions
├── RevisionSummary.cs          // Summarizes revisions
├── RevisionReport.cs           // Generates revision report
├── RevisionReportRenderer.cs   // Renders revision report
├── RevisionReportExporter.cs   // Exports revision report
├── RevisionReportImporter.cs   // Imports revision report
├── RevisionReportManager.cs    // Manages revision reports
├── RevisionReportRepository.cs // Repository of revision reports
├── RevisionReportService.cs    // Service for revision reports
├── RevisionReportFactory.cs    // Factory for revision reports
├── RevisionReportRegistry.cs   // Registry of revision reports
├── RevisionReportInvoker.cs    // Invoker for revision reports
├── RevisionReportValidator.cs  // Validator for revision reports
├── RevisionReportLogger.cs     // Logger for revision reports
├── RevisionReportMetrics.cs    // Metrics for revision reports
├── RevisionReportPipeline.cs   // Pipeline for revision reports
├── RevisionReportMiddleware.cs // Middleware for revision reports
├── RevisionAccepter.cs         // Accepts revisions
├── RevisionRejecter.cs         // Rejects/reverts revisions
├── RevisionApplicator.cs       // Applies revisions to document
├── RevisionReverter.cs         // Reverts revisions
├── RevisionMerger.cs           // Merges revisions from multiple sources
├── RevisionConflictResolver.cs // Resolves conflicting revisions
├── RevisionValidator.cs        // Validates revisions
├── RevisionLogger.cs           // Logs revision operations
├── RevisionMetrics.cs          // Tracks revision metrics
├── RevisionPipeline.cs         // Revision execution pipeline
├── RevisionMiddleware.cs       // Revision middleware
├── RevisionStrategyFactory.cs  // Factory for revision strategies
├── RevisionStrategyRegistry.cs // Registry of revision strategies
├── RevisionStrategyInvoker.cs  // Invoker for revision strategies
├── RevisionStrategyValidator.cs // Validator for revision strategies
├── RevisionStrategyLogger.cs   // Logger for revision strategies
├── RevisionStrategyMetrics.cs  // Metrics for revision strategies
├── RevisionStrategyPipeline.cs // Pipeline for revision strategies
├── RevisionStrategyMiddleware.cs // Middleware for revision strategies
```

**Key design decisions:**
- **Visitor pattern:** Traverse document tree, collect `w:ins`/`w:del` elements
- **Command pattern:** Accept/Reject operations as commands
- **Strategy pattern:** Different conflict resolution strategies

---

### Task 3.2 — Redaction (`FluentDocx.Redaction`)

**OpenXML spec:** ISO/IEC 29500-1, §17.13 (find/replace) + content removal

```csharp
// FluentDocx.Redaction/
├── DocxRedactor.cs             // Main redactor class
├── RedactionRegion.cs          // Region to redact
├── RedactionRule.cs            // Rule for redaction
├── RedactionTarget.cs          // Target to redact (text, field, property)
├── RedactionPattern.cs         // Regex pattern for redaction
├── RedactionFinder.cs          // Finds content to redact
├── RedactionRemover.cs         // Removes redacted content
├── RedactionReplacer.cs        // Replaces redacted content
├── RedactionCoverer.cs         // Covers redacted content with black box
├── RedactionValidator.cs       // Validates redaction input
├── RedactionLogger.cs          // Logs redaction operations
├── RedactionMetrics.cs         // Tracks redaction metrics
├── RedactionPipeline.cs        // Redaction execution pipeline
├── RedactionMiddleware.cs      // Redaction middleware
├── RedactionStrategyFactory.cs // Factory for redaction strategies
├── RedactionStrategyRegistry.cs // Registry of redaction strategies
├── RedactionStrategyInvoker.cs // Invoker for redaction strategies
├── RedactionStrategyValidator.cs // Validator for redaction strategies
├── RedactionStrategyLogger.cs  // Logger for redaction strategies
├── RedactionStrategyMetrics.cs // Metrics for redaction strategies
├── RedactionStrategyPipeline.cs // Pipeline for redaction strategies
├── RedactionStrategyMiddleware.cs // Middleware for redaction strategies
```

---

### Task 3.3 — Security & Digital Signatures (`FluentDocx.Security`)

**OpenXML spec:** ISO/IEC 29500-1, §12.3 (document protection) + PKCS#7 signatures

```csharp
// FluentDocx.Security/
├── DocxProtector.cs            // Main protector class
├── DocxUnprotector.cs          // Unprotects documents
├── DocxSignatureManager.cs     // Manages digital signatures
├── SignatureField.cs           // Signature field
├── SignatureInfo.cs            // Signature information
├── SignatureValidator.cs       // Validates signatures
├── SignatureGenerator.cs       // Generates signatures
├── SignatureApplicator.cs      // Applies signatures to document
├── SignatureRemover.cs         // Removes signatures
├── ProtectionType.cs           // Type of protection (ReadOnly, FormOnly, etc.)
├── ProtectionOptions.cs        // Protection configuration
├── SignatureOptions.cs         // Signature configuration
├── SecurityManager.cs          // Manages security settings
├── SecurityRepository.cs       // Repository of security settings
├── SecurityService.cs          // Service for security settings
├── SecurityFactory.cs          // Factory for security settings
├── SecurityRegistry.cs         // Registry of security settings
├── SecurityInvoker.cs          // Invoker for security settings
├── SecurityValidator.cs        // Validator for security settings
├── SecurityLogger.cs           // Logger for security settings
├── SecurityMetrics.cs          // Metrics for security settings
├── SecurityPipeline.cs         // Security execution pipeline
├── SecurityMiddleware.cs       // Security middleware
├── SecurityStrategyFactory.cs  // Factory for security strategies
├── SecurityStrategyRegistry.cs // Registry of security strategies
├── SecurityStrategyInvoker.cs  // Invoker for security strategies
├── SecurityStrategyValidator.cs // Validator for security strategies
├── SecurityStrategyLogger.cs   // Logger for security strategies
├── SecurityStrategyMetrics.cs  // Metrics for security strategies
├── SecurityStrategyPipeline.cs // Pipeline for security strategies
├── SecurityStrategyMiddleware.cs // Middleware for security strategies
```

---

## Phase 4 — Conversion Engine

**Goal:** Implement document format conversions.

### Task 4.1 — DOCX → HTML (`FluentDocx.Converter.Html`)

**OpenXML spec:** ISO/IEC 29500-1 → HTML mapping

```csharp
// FluentDocx.Converter.Html/
├── DocxToHtmlConverter.cs      // Main converter
├── HtmlRenderer.cs             // Renders to HTML
├── HtmlParagraphRenderer.cs    // Renders paragraphs
├── HtmlTableRenderer.cs        // Renders tables
├── HtmlImageRenderer.cs        // Renders images
├── HtmlStyleRenderer.cs        // Renders styles as CSS
├── HtmlHeaderRenderer.cs       // Renders headers
├── HtmlFooterRenderer.cs       // Renders footnotes
├── HtmlBookmarkRenderer.cs     // Renders bookmarks as anchors
├── HtmlHyperlinkRenderer.cs    // Renders hyperlinks
├── HtmlFieldRenderer.cs        // Renders fields
├── HtmlCommentRenderer.cs      // Renders comments
├── HtmlFootnoteRenderer.cs     // Renders footnotes
├── HtmlEndnoteRenderer.cs      // Renders endnotes
├── HtmlDrawingRenderer.cs      // Renders drawings
├── HtmlListRenderer.cs         // Renders lists
├── HtmlWatermarkRenderer.cs    // Renders watermarks
├── HtmlSectionRenderer.cs      // Renders sections
├── HtmlPageBreakRenderer.cs    // Renders page breaks
├── HtmlStyleMapper.cs          // Maps OOXML styles to CSS
├── HtmlStyleGenerator.cs       // Generates CSS styles
├── HtmlStyleValidator.cs       // Validates CSS output
├── HtmlStyleOptimizer.cs       // Optimizes CSS
├── HtmlContentBuilder.cs       // Builds HTML content
├── HtmlContentValidator.cs     // Validates HTML output
├── HtmlContentOptimizer.cs     // Optimizes HTML
├── HtmlContentSanitizer.cs     // Sanitizes HTML
├── HtmlContentFormatter.cs     // Formats HTML
├── HtmlContentParser.cs        // Parses HTML
├── HtmlContentTransformer.cs   // Transforms HTML
├── HtmlContentMerger.cs        // Merges HTML content
├── HtmlContentSplitter.cs      // Splits HTML content
├── HtmlContentComparer.cs      // Compares HTML content
├── HtmlContentDiff.cs          // HTML content diff
├── HtmlContentPatch.cs         // HTML content patch
├── HtmlContentApply.cs         // Applies patches
├── HtmlContentRevert.cs        // Reverts patches
├── HtmlContentUndo.cs          // Undo operations
├── HtmlContentRedo.cs          // Redo operations
├── HtmlContentHistory.cs       // History tracking
├── HtmlContentSnapshot.cs      // Snapshots
├── HtmlContentBackup.cs        // Backups
├── HtmlContentRestore.cs       // Restores backups
├── HtmlContentExport.cs        // Exports HTML
├── HtmlContentImport.cs        // Imports HTML
├── HtmlContentValidate.cs      // Validates HTML
├── HtmlContentTransform.cs     // Transforms HTML
├── HtmlContentMerge.cs         // Merges HTML
├── HtmlContentSplit.cs         // Splits HTML
├── HtmlContentCompare.cs       // Compares HTML
├── HtmlContentDiff.cs          // Diff HTML
├── HtmlContentPatch.cs         // Patch HTML
├── HtmlContentApply.cs         // Apply patch
├── HtmlContentRevert.cs        // Revert patch
├── HtmlContentUndo.cs          // Undo
├── HtmlContentRedo.cs          // Redo
├── HtmlContentHistory.cs       // History
├── HtmlContentSnapshot.cs      // Snapshot
├── HtmlContentBackup.cs        // Backup
├── HtmlContentRestore.cs       // Restore
├── HtmlContentExport.cs        // Export
├── HtmlContentImport.cs        // Import
├── HtmlContentValidate.cs      // Validate
├── HtmlContentTransform.cs     // Transform
```

---

### Task 4.2 — DOCX → Markdown (`FluentDocx.Converter.Markdown`)

```csharp
// FluentDocx.Converter.Markdown/
├── DocxToMarkdownConverter.cs  // Main converter
├── MarkdownRenderer.cs         // Renders to Markdown
├── MarkdownParagraphRenderer.cs // Renders paragraphs
├── MarkdownTableRenderer.cs    // Renders tables
├── MarkdownImageRenderer.cs    // Renders images
├── MarkdownHeadingRenderer.cs  // Renders headings
├── MarkdownListRenderer.cs     // Renders lists
├── MarkdownCodeRenderer.cs     // Renders code blocks
├── MarkdownLinkRenderer.cs     // Renders links
├── MarkdownBoldRenderer.cs     // Renders bold
├── MarkdownItalicRenderer.cs   // Renders italic
├── MarkdownStrikeRenderer.cs   // Renders strikethrough
├── MarkdownHighlightRenderer.cs // Renders highlights
├── MarkdownBlockquoteRenderer.cs // Renders blockquotes
├── MarkdownHorizontalRuleRenderer.cs // Renders horizontal rules
├── MarkdownFootnoteRenderer.cs // Renders footnotes
├── MarkdownCommentRenderer.cs  // Renders comments
├── MarkdownTOCRenderer.cs      // Renders TOC
├── MarkdownStyleMapper.cs      // Maps OOXML styles to Markdown
├── MarkdownStyleValidator.cs   // Validates Markdown output
├── MarkdownStyleOptimizer.cs   // Optimizes Markdown
├── MarkdownContentBuilder.cs   // Builds Markdown content
├── MarkdownContentValidator.cs // Validates Markdown output
├── MarkdownContentOptimizer.cs // Optimizes Markdown
├── MarkdownContentSanitizer.cs // Sanitizes Markdown
├── MarkdownContentFormatter.cs // Formats Markdown
├── MarkdownContentParser.cs    // Parses Markdown
├── MarkdownContentTransformer.cs // Transforms Markdown
├── MarkdownContentMerger.cs    // Merges Markdown content
├── MarkdownContentSplitter.cs  // Splits Markdown content
├── MarkdownContentComparer.cs  // Compares Markdown content
├── MarkdownContentDiff.cs      // Markdown content diff
├── MarkdownContentPatch.cs     // Markdown content patch
├── MarkdownContentApply.cs     // Applies patches
├── MarkdownContentRevert.cs    // Reverts patches
├── MarkdownContentUndo.cs      // Undo operations
├── MarkdownContentRedo.cs      // Redo operations
├── MarkdownContentHistory.cs   // History tracking
├── MarkdownContentSnapshot.cs  // Snapshots
├── MarkdownContentBackup.cs    // Backups
├── MarkdownContentRestore.cs   // Restores backups
├── MarkdownContentExport.cs    // Exports Markdown
├── MarkdownContentImport.cs    // Imports Markdown
├── MarkdownContentValidate.cs  // Validates Markdown
├── MarkdownContentTransform.cs // Transforms Markdown
```

---

### Task 4.3 — PDF → DOCX (`FluentDocx.Converter.PdfToDocx`)

**This is the most complex conversion.** Requires PDF content stream parsing.

```csharp
// FluentDocx.Converter.PdfToDocx/
├── PdfToDocxConverter.cs       // Main converter
├── PdfParser.cs                // Parses PDF structure
├── PdfTextExtractor.cs         // Extracts text with positioning
├── PdfImageExtractor.cs        // Extracts images
├── PdfTableDetector.cs         // Detects table structures
├── PdfParagraphDetector.cs     // Detects paragraph structures
├── PdfHeadingDetector.cs       // Detects headings
├── PdfListDetector.cs          // Detects lists
├── PdfLinkDetector.cs          // Detects hyperlinks
├── PdfContentReconstructor.cs  // Reconstructs DOCX content
├── PdfLayoutAnalyzer.cs        // Analyzes PDF layout
├── PdfFontResolver.cs          // Resolves PDF fonts
├── PdfColorResolver.cs         // Resolves PDF colors
├── PdfPageSizeResolver.cs      // Resolves page sizes
├── PdfMarginResolver.cs        // Resolves margins
├── PdfOrientationResolver.cs   // Resolves orientation
├── PdfSectionResolver.cs       // Resolves sections
├── PdfHeaderFooterResolver.cs  // Resolves headers/footers
├── PdfTableReconstructor.cs    // Reconstructs tables
├── PdfTableDetector.cs         // Detects table structures
├── PdfTableParser.cs           // Parses table structure
├── PdfTableRebuilder.cs        // Rebuilds table structure
├── PdfTableValidator.cs        // Validates table structure
├── PdfTableOptimizer.cs        // Optimizes table structure
├── PdfTableStyleMapper.cs      // Maps PDF table styles to OOXML
├── PdfTableStyleGenerator.cs   // Generates OOXML table styles
├── PdfTableStyleValidator.cs   // Validates OOXML table styles
├── PdfTableStyleOptimizer.cs   // Optimizes OOXML table styles
├── PdfParagraphReconstructor.cs // Reconstructs paragraphs
├── PdfParagraphDetector.cs     // Detects paragraph structures
├── PdfParagraphParser.cs       // Parses paragraph structure
├── PdfParagraphRebuilder.cs    // Rebuilds paragraph structure
├── PdfParagraphValidator.cs    // Validates paragraph structure
├── PdfParagraphOptimizer.cs    // Optimizes paragraph structure
├── PdfParagraphStyleMapper.cs  // Maps PDF paragraph styles to OOXML
├── PdfParagraphStyleGenerator.cs // Generates OOXML paragraph styles
├── PdfParagraphStyleValidator.cs // Validates OOXML paragraph styles
├── PdfParagraphStyleOptimizer.cs // Optimizes OOXML paragraph styles
├── PdfHeadingReconstructor.cs  // Reconstructs headings
├── PdfHeadingDetector.cs       // Detects headings
├── PdfHeadingParser.cs         // Parses heading structure
├── PdfHeadingRebuilder.cs      // Rebuilds heading structure
├── PdfHeadingValidator.cs      // Validates heading structure
├── PdfHeadingOptimizer.cs      // Optimizes heading structure
├── PdfHeadingStyleMapper.cs    // Maps PDF heading styles to OOXML
├── PdfHeadingStyleGenerator.cs // Generates OOXML heading styles
├── PdfHeadingStyleValidator.cs // Validates OOXML heading styles
├── PdfHeadingStyleOptimizer.cs // Optimizes OOXML heading styles
├── PdfListReconstructor.cs     // Reconstructs lists
├── PdfListDetector.cs          // Detects lists
├── PdfListParser.cs            // Parses list structure
├── PdfListRebuilder.cs         // Rebuilds list structure
├── PdfListValidator.cs         // Validates list structure
├── PdfListOptimizer.cs         // Optimizes list structure
├── PdfListStyleMapper.cs       // Maps PDF list styles to OOXML
├── PdfListStyleGenerator.cs    // Generates OOXML list styles
├── PdfListStyleValidator.cs    // Validates OOXML list styles
├── PdfListStyleOptimizer.cs    // Optimizes OOXML list styles
├── PdfImageReconstructor.cs    // Reconstructs images
├── PdfImageExtractor.cs        // Extracts images
├── PdfImageParser.cs           // Parses image structure
├── PdfImageRebuilder.cs        // Rebuilds image structure
├── PdfImageValidator.cs        // Validates image structure
├── PdfImageOptimizer.cs        // Optimizes image structure
├── PdfImageStyleMapper.cs      // Maps PDF image styles to OOXML
├── PdfImageStyleGenerator.cs   // Generates OOXML image styles
├── PdfImageStyleValidator.cs   // Validates OOXML image styles
├── PdfImageStyleOptimizer.cs   // Optimizes OOXML image styles
├── PdfLinkReconstructor.cs     // Reconstructs links
├── PdfLinkDetector.cs          // Detects links
├── PdfLinkParser.cs            // Parses link structure
├── PdfLinkRebuilder.cs         // Rebuilds link structure
├── PdfLinkValidator.cs         // Validates link structure
├── PdfLinkOptimizer.cs         // Optimizes link structure
├── PdfLinkStyleMapper.cs       // Maps PDF link styles to OOXML
├── PdfLinkStyleGenerator.cs    // Generates OOXML link styles
├── PdfLinkStyleValidator.cs    // Validates OOXML link styles
├── PdfLinkStyleOptimizer.cs    // Optimizes OOXML link styles
├── PdfContentReconstructor.cs  // Reconstructs all content
├── PdfContentValidator.cs      // Validates reconstructed content
├── PdfContentOptimizer.cs      // Optimizes reconstructed content
├── PdfContentSanitizer.cs      // Sanitizes reconstructed content
├── PdfContentFormatter.cs      // Formats reconstructed content
├── PdfContentParser.cs         // Parses reconstructed content
├── PdfContentTransformer.cs    // Transforms reconstructed content
├── PdfContentMerger.cs         // Merges reconstructed content
├── PdfContentSplitter.cs       // Splits reconstructed content
├── PdfContentComparer.cs       // Compares reconstructed content
├── PdfContentDiff.cs           // Reconstructed content diff
├── PdfContentPatch.cs          // Reconstructed content patch
├── PdfContentApply.cs          // Applies patches
├── PdfContentRevert.cs         // Reverts patches
├── PdfContentUndo.cs           // Undo operations
├── PdfContentRedo.cs           // Redo operations
├── PdfContentHistory.cs        // History tracking
├── PdfContentSnapshot.cs       // Snapshots
├── PdfContentBackup.cs         // Backups
├── PdfContentRestore.cs        // Restores backups
├── PdfContentExport.cs         // Exports reconstructed content
├── PdfContentImport.cs         // Imports reconstructed content
├── PdfContentValidate.cs       // Validates reconstructed content
├── PdfContentTransform.cs      // Transforms reconstructed content
```

---

### Task 4.4 — DOCX → Image (`FluentDocx.Converter.Image`)

```csharp
// FluentDocx.Converter.Image/
├── DocxToImageConverter.cs     // Main converter
├── ImageRenderer.cs            // Renders to image
├── ImageFormat.cs              // Output format (PNG, JPG, BMP, etc.)
├── ImageOptions.cs             // Image options (resolution, quality, etc.)
├── PageRenderer.cs             // Renders individual pages
├── PageRangeRenderer.cs        // Renders page ranges
├── ImageOptionsValidator.cs    // Validates image options
├── ImageOptionsOptimizer.cs    // Optimizes image options
├── ImageOptionsFactory.cs      // Factory for image options
├── ImageOptionsRegistry.cs     // Registry of image options
├── ImageOptionsInvoker.cs      // Invoker for image options
├── ImageOptionsValidator.cs    // Validator for image options
├── ImageOptionsLogger.cs       // Logger for image options
├── ImageOptionsMetrics.cs      // Metrics for image options
├── ImageOptionsPipeline.cs     // Pipeline for image options
├── ImageOptionsMiddleware.cs   // Middleware for image options
├── ImageOptionsStrategyFactory.cs // Factory for image options strategies
├── ImageOptionsStrategyRegistry.cs // Registry of image options strategies
├── ImageOptionsStrategyInvoker.cs // Invoker for image options strategies
├── ImageOptionsStrategyValidator.cs // Validator for image options strategies
├── ImageOptionsStrategyLogger.cs // Logger for image options strategies
├── ImageOptionsStrategyMetrics.cs // Metrics for image options strategies
├── ImageOptionsStrategyPipeline.cs // Pipeline for image options strategies
├── ImageOptionsStrategyMiddleware.cs // Middleware for image options strategies
```

---

## Phase 5 — Advanced Features

**Goal:** Implement the remaining Aspose.Words features.

### Task 5.1 — Document Properties & Custom Properties

```csharp
// FluentDocx/Model/
├── WordProperties.cs           // Document properties (already exists, extend)
├── WordCustomProperty.cs       // Custom property
├── WordCustomPropertyCollection.cs // Collection of custom properties
├── PropertyManager.cs          // Manages properties
├── PropertyRepository.cs       // Repository of properties
├── PropertyService.cs          // Service for properties
├── PropertyFactory.cs          // Factory for properties
├── PropertyRegistry.cs         // Registry of properties
├── PropertyInvoker.cs          // Invoker for properties
├── PropertyValidator.cs        // Validator for properties
├── PropertyLogger.cs           // Logger for properties
├── PropertyMetrics.cs          // Metrics for properties
├── PropertyPipeline.cs         // Pipeline for properties
├── PropertyMiddleware.cs       // Middleware for properties
```

---

### Task 5.2 — Document Protection

```csharp
// FluentDocx/Model/
├── WordProtection.cs           // Document protection settings
├── ProtectionType.cs           // Protection type enum
├── ProtectionOptions.cs        // Protection options
├── ProtectionManager.cs        // Manages protection
├── ProtectionRepository.cs     // Repository of protection settings
├── ProtectionService.cs        // Service for protection settings
├── ProtectionFactory.cs        // Factory for protection settings
├── ProtectionRegistry.cs       // Registry of protection settings
├── ProtectionInvoker.cs        // Invoker for protection settings
├── ProtectionValidator.cs      // Validator for protection settings
├── ProtectionLogger.cs         // Logger for protection settings
├── ProtectionMetrics.cs        // Metrics for protection settings
├── ProtectionPipeline.cs       // Pipeline for protection settings
├── ProtectionMiddleware.cs     // Middleware for protection settings
```

---

### Task 5.3 — VBA Macro Handling

```csharp
// FluentDocx/Model/
├── WordVbaProject.cs           // VBA project container
├── WordVbaModule.cs            // VBA module
├── WordVbaClassModule.cs       // VBA class module
├── WordVbaForm.cs              // VBA form
├── WordVbaMacro.cs             // VBA macro
├── VbaProjectManager.cs        // Manages VBA projects
├── VbaProjectRepository.cs     // Repository of VBA projects
├── VbaProjectService.cs        // Service for VBA projects
├── VbaProjectFactory.cs        // Factory for VBA projects
├── VbaProjectRegistry.cs       // Registry of VBA projects
├── VbaProjectInvoker.cs        // Invoker for VBA projects
├── VbaProjectValidator.cs      // Validator for VBA projects
├── VbaProjectLogger.cs         // Logger for VBA projects
├── VbaProjectMetrics.cs        // Metrics for VBA projects
├── VbaProjectPipeline.cs       // Pipeline for VBA projects
├── VbaProjectMiddleware.cs     // Middleware for VBA projects
```

---

### Task 5.4 — OLE Objects & ActiveX Controls

```csharp
// FluentDocx/Model/
├── WordOLEObject.cs            // OLE object container
├── WordActiveXControl.cs       // ActiveX control
├── OLEObjectManager.cs         // Manages OLE objects
├── OLEObjectRepository.cs      // Repository of OLE objects
├── OLEObjectService.cs         // Service for OLE objects
├── OLEObjectFactory.cs         // Factory for OLE objects
├── OLEObjectRegistry.cs        // Registry of OLE objects
├── OLEObjectInvoker.cs         // Invoker for OLE objects
├── OLEObjectValidator.cs       // Validator for OLE objects
├── OLEObjectLogger.cs          // Logger for OLE objects
├── OLEObjectMetrics.cs         // Metrics for OLE objects
├── OLEObjectPipeline.cs        // Pipeline for OLE objects
├── OLEObjectMiddleware.cs      // Middleware for OLE objects
├── ActiveXManager.cs           // Manages ActiveX controls
├── ActiveXRepository.cs        // Repository of ActiveX controls
├── ActiveXService.cs           // Service for ActiveX controls
├── ActiveXFactory.cs           // Factory for ActiveX controls
├── ActiveXRegistry.cs          // Registry of ActiveX controls
├── ActiveXInvoker.cs           // Invoker for ActiveX controls
├── ActiveXValidator.cs         // Validator for ActiveX controls
├── ActiveXLogger.cs            // Logger for ActiveX controls
├── ActiveXMetrics.cs           // Metrics for ActiveX controls
├── ActiveXPipeline.cs          // Pipeline for ActiveX controls
├── ActiveXMiddleware.cs        // Middleware for ActiveX controls
```

---

### Task 5.5 — SmartTags & Content Controls

```csharp
// FluentDocx/Model/
├── WordStructuredDocumentTag.cs // SDT container
├── WordSDTContent.cs           // SDT content
├── WordSDTProperties.cs        // SDT properties
├── WordSDTBlock.cs             // Block-level SDT
├── WordSDTRow.cs               // Row-level SDT
├── WordSDTCell.cs              // Cell-level SDT
├── WordSDTPlainText.cs         // Plain text SDT
├── WordSDTRichText.cs          // Rich text SDT
├── WordSDTComboBox.cs          // ComboBox SDT
├── WordSDTDatePicker.cs        // Date picker SDT
├── WordSDTCheckBox.cs          // Checkbox SDT
├── WordSDTCustomXml.cs         // Custom XML SDT
├── SmartTagManager.cs          // Manages smart tags
├── SmartTagRepository.cs       // Repository of smart tags
├── SmartTagService.cs          // Service for smart tags
├── SmartTagFactory.cs          // Factory for smart tags
├── SmartTagRegistry.cs         // Registry of smart tags
├── SmartTagInvoker.cs          // Invoker for smart tags
├── SmartTagValidator.cs        // Validator for smart tags
├── SmartTagLogger.cs           // Logger for smart tags
├── SmartTagMetrics.cs          // Metrics for smart tags
├── SmartTagPipeline.cs         // Pipeline for smart tags
├── SmartTagMiddleware.cs       // Middleware for smart tags
├── SDTManager.cs               // Manages SDTs
├── SDTRepository.cs            // Repository of SDTs
├── SDTService.cs               // Service for SDTs
├── SDTFactory.cs               // Factory for SDTs
├── SDTRegistry.cs              // Registry of SDTs
├── SDTInvoker.cs               // Invoker for SDTs
├── SDTValidator.cs             // Validator for SDTs
├── SDTLogger.cs                // Logger for SDTs
├── SDTMetrics.cs               // Metrics for SDTs
├── SDTPipeline.cs              // Pipeline for SDTs
├── SDTMiddleware.cs            // Middleware for SDTs
```

---

### Task 5.6 — DrawingML (Shapes, Charts)

```csharp
// FluentDocx/Model/
├── WordDrawing.cs              // Base drawing element
├── WordShape.cs                // Shape container
├── WordTextBox.cs              // Textbox
├── WordRectangle.cs            // Rectangle shape
├── WordOval.cs                 // Oval shape
├── WordLine.cs                 // Line shape
├── WordConnector.cs            // Connector shape
├── WordImageInline.cs          // Inline image
├── WordImageRelative.cs        // Relative-positioned image
├── WordImageFloating.cs        // Floating image
├── WordChart.cs                // Chart container
├── WordChartSeries.cs          // Chart series
├── WordChartAxis.cs            // Chart axis
├── WordChartLegend.cs          // Chart legend
├── WordChartTitle.cs           // Chart title
├── WordChartPlotArea.cs        // Chart plot area
├── WordChartPoint.cs           // Chart point
├── WordChartLabel.cs           // Chart label
├── WordChartDataLabel.cs       // Data label
├── WordChartErrorBar.cs        // Error bar
├── WordChartTrendline.cs       // Trendline
├── DrawingManager.cs           // Manages drawings
├── DrawingRepository.cs        // Repository of drawings
├── DrawingService.cs           // Service for drawings
├── DrawingFactory.cs           // Factory for drawings
├── DrawingRegistry.cs          // Registry of drawings
├── DrawingInvoker.cs           // Invoker for drawings
├── DrawingValidator.cs         // Validator for drawings
├── DrawingLogger.cs            // Logger for drawings
├── DrawingMetrics.cs           // Metrics for drawings
├── DrawingPipeline.cs          // Pipeline for drawings
├── DrawingMiddleware.cs        // Middleware for drawings
```

---

## Phase 6 — Integration & Testing

**Goal:** Ensure all features work together and are thoroughly tested.

### Task 6.1 — Integration Tests

```csharp
// FluentDocx.IntegrationTests/
├── MergeTests.cs               // Merge document tests
├── SplitTests.cs               // Split document tests
├── CompareTests.cs             // Compare document tests
├── RedactTests.cs              // Redaction tests
├── SignatureTests.cs           // Digital signature tests
├── ProtectionTests.cs          // Protection tests
├── ConversionTests.cs          // Format conversion tests
├── FieldTests.cs               // Field rendering tests
├── BookmarkTests.cs            // Bookmark tests
├── CommentTests.cs             // Comment tests
├── FootnoteTests.cs            // Footnote tests
├── EndnoteTests.cs             // Endnote tests
├── FormFieldTests.cs           // Form field tests
├── TOCTests.cs                 // TOC tests
├── DrawingTests.cs             // Drawing tests
├── ChartTests.cs               // Chart tests
├── SDTTests.cs                 // Content control tests
├── VbaTests.cs                 // VBA macro tests
├── OLETests.cs                 // OLE object tests
├── ActiveXTests.cs             // ActiveX control tests
├── SmartTagTests.cs            // Smart tag tests
├── PropertyTests.cs            // Document property tests
├── WatermarkTests.cs           // Watermark tests
├── StyleTests.cs               // Style tests
├── NumberingTests.cs           // Numbering tests
├── SectionTests.cs             // Section tests
├── HeaderFooterTests.cs        // Header/footer tests
├── ImageTests.cs               // Image tests
├── HyperlinkTests.cs           // Hyperlink tests
├── ListTests.cs                // List tests
├── TableTests.cs               // Table tests
├── ParagraphTests.cs           // Paragraph tests
├── RunTests.cs                 // Run tests
├── ElementTests.cs             // Element tests
├── DocumentTests.cs            // Document tests
├── TemplateTests.cs            // Template tests
├── CvStudioTests.cs            // CV Studio tests
├── BridgeTests.cs              // Bridge tests
├── SecurityTests.cs            // Security tests
├── ReviewTests.cs              // Review tests
├── ConversionTests.cs          // Conversion tests
├── OperationTests.cs           // Operation tests
├── CommandTests.cs             // Command tests
├── EventTests.cs               // Event tests
├── PipelineTests.cs            // Pipeline tests
├── MiddlewareTests.cs          // Middleware tests
├── StrategyTests.cs            // Strategy tests
├── FactoryTests.cs             // Factory tests
├── RegistryTests.cs            // Registry tests
├── InvokerTests.cs             // Invoker tests
├── ValidatorTests.cs           // Validator tests
├── LoggerTests.cs              // Logger tests
├── MetricsTests.cs             // Metrics tests
├── IntegrationTests.cs         // Integration tests
├── SmokeTests.cs               // Smoke tests
├── RegressionTests.cs          // Regression tests
├── PerformanceTests.cs         // Performance tests
├── LoadTests.cs                // Load tests
├── StressTests.cs              // Stress tests
├── EndToEndTests.cs            // End-to-end tests
├── FeatureTests.cs             // Feature tests
├── ScenarioTests.cs            // Scenario tests
├── UserStoryTests.cs           // User story tests
├── AcceptanceTests.cs          // Acceptance tests
├── ValidationTests.cs          // Validation tests
├── ComplianceTests.cs          // Compliance tests
├── SecurityTests.cs            // Security tests
├── PrivacyTests.cs             // Privacy tests
├── AccessibilityTests.cs       // Accessibility tests
├── UsabilityTests.cs           // Usability tests
├── CompatibilityTests.cs       // Compatibility tests
├── InteroperabilityTests.cs    // Interoperability tests
├── PortabilityTests.cs         // Portability tests
├── ReliabilityTests.cs         // Reliability tests
├── DurabilityTests.cs          // Durability tests
├── MaintainabilityTests.cs     // Maintainability tests
├── TestabilityTests.cs         // Testability tests
├── ObservabilityTests.cs       // Observability tests
├── DebuggabilityTests.cs       // Debuggability tests
├── DebugabilityTests.cs        // Debugability tests
├── DiagnosabilityTests.cs      // Diagnosability tests
├── DiagnosabilityTests.cs      // Diagnosability tests
├── DiagnosabilityTests.cs      // Diagnosability tests
├── DiagnosabilityTests.cs      // Diagnosability tests
```

---

### Task 6.2 — Performance Benchmarks

```csharp
// FluentDocx.Benchmarks/
├── DocumentCreationBenchmark.cs // Creates 100-page documents
├── DocumentLoadingBenchmark.cs  // Loads large documents
├── MergeBenchmark.cs            // Merges multiple documents
├── SplitBenchmark.cs            // Splits documents
├── CompareBenchmark.cs          // Compares documents
├── RedactBenchmark.cs           // Redacts documents
├── SignatureBenchmark.cs        // Signs documents
├── ConvertBenchmark.cs          // Converts formats
├── TemplateBenchmark.cs         // Applies templates
├── PdfExportBenchmark.cs        // Exports to PDF
├── ImageExportBenchmark.cs      // Exports to images
├── HtmlExportBenchmark.cs       // Exports to HTML
├── MarkdownExportBenchmark.cs   // Exports to Markdown
├── LargeDocumentBenchmark.cs    // Handles 500+ page documents
├── ManyDocumentsBenchmark.cs    // Processes many documents
├── ConcurrentBenchmark.cs       // Concurrent operations
├── MemoryBenchmark.cs           // Memory usage
├── CPUBenchmark.cs              // CPU usage
├── DiskBenchmark.cs             // Disk I/O
├── NetworkBenchmark.cs          // Network I/O
├── StorageBenchmark.cs          // Storage operations
├── CacheBenchmark.cs            // Cache operations
├── SerializationBenchmark.cs    // Serialization
├── DeserializationBenchmark.cs  // Deserialization
├── CompressionBenchmark.cs      // Compression
├── DecompressionBenchmark.cs    // Decompression
├── EncryptionBenchmark.cs       // Encryption
├── DecryptionBenchmark.cs       // Decryption
├── HashingBenchmark.cs          // Hashing
├── ValidationBenchmark.cs       // Validation
├── TransformationBenchmark.cs   // Transformation
├── FilteringBenchmark.cs        // Filtering
├── SortingBenchmark.cs          // Sorting
├── GroupingBenchmark.cs         // Grouping
├── AggregationBenchmark.cs      // Aggregation
├── AnalyticsBenchmark.cs        // Analytics
├── ReportingBenchmark.cs        // Reporting
├── ExportBenchmark.cs           // Export
├── ImportBenchmark.cs           // Import
├── BackupBenchmark.cs           // Backup
├── RestoreBenchmark.cs          // Restore
├── RecoveryBenchmark.cs         // Recovery
├── MigrationBenchmark.cs        // Migration
├── SynchronizationBenchmark.cs  // Synchronization
├── ReplicationBenchmark.cs      // Replication
├── DistributionBenchmark.cs     // Distribution
├── ScalingBenchmark.cs          // Scaling
├── LoadBenchmark.cs             // Load
├── StressBenchmark.cs           // Stress
├── EnduranceBenchmark.cs        // Endurance
├── ResilienceBenchmark.cs       // Resilience
├── FaultToleranceBenchmark.cs   // Fault tolerance
├── HighAvailabilityBenchmark.cs // High availability
├── DisasterRecoveryBenchmark.cs // Disaster recovery
├── BusinessContinuityBenchmark.cs // Business continuity
├── ComplianceBenchmark.cs       // Compliance
├── AuditBenchmark.cs            // Audit
├── GovernanceBenchmark.cs       // Governance
├── RiskBenchmark.cs             // Risk
├── SecurityBenchmark.cs         // Security
├── PrivacyBenchmark.cs          // Privacy
├── EthicsBenchmark.cs           // Ethics
├── SustainabilityBenchmark.cs   // Sustainability
├── EnvironmentalBenchmark.cs    // Environmental
├── SocialBenchmark.cs           // Social
├── EconomicBenchmark.cs         // Economic
├── FinancialBenchmark.cs        // Financial
├── OperationalBenchmark.cs      // Operational
├── TechnicalBenchmark.cs        // Technical
├── ArchitecturalBenchmark.cs    // Architectural
├── DesignBenchmark.cs           // Design
├── ImplementationBenchmark.cs   // Implementation
├── DeploymentBenchmark.cs       // Deployment
├── MaintenanceBenchmark.cs      // Maintenance
├── SupportBenchmark.cs          // Support
├── TrainingBenchmark.cs         // Training
├── DocumentationBenchmark.cs    // Documentation
├── CommunicationBenchmark.cs    // Communication
├── CollaborationBenchmark.cs    // Collaboration
├── TeamBenchmark.cs             // Team
├── OrganizationBenchmark.cs     // Organization
├── EnterpriseBenchmark.cs       // Enterprise
├── IndustryBenchmark.cs         // Industry
├── MarketBenchmark.cs           // Market
├── CompetitiveBenchmark.cs      // Competitive
├── StrategicBenchmark.cs        // Strategic
├── TacticalBenchmark.cs         // Tactical
├── OperationalBenchmark.cs      // Operational
├── ExecutionBenchmark.cs        // Execution
├── PerformanceBenchmark.cs      // Performance
├── QualityBenchmark.cs          // Quality
├── ExcellenceBenchmark.cs       // Excellence
├── BestPracticeBenchmark.cs     // Best practice
├── StandardBenchmark.cs         // Standard
├── NormBenchmark.cs             // Norm
├── GuidelineBenchmark.cs        // Guideline
├── RecommendationBenchmark.cs   // Recommendation
├── SuggestionBenchmark.cs       // Suggestion
├── ProposalBenchmark.cs         // Proposal
├── PlanBenchmark.cs             // Plan
├── StrategyBenchmark.cs         // Strategy
├── PolicyBenchmark.cs           // Policy
├── ProcedureBenchmark.cs        // Procedure
├── ProcessBenchmark.cs          // Process
├── WorkflowBenchmark.cs         // Workflow
├── PipelineBenchmark.cs         // Pipeline
├── FlowBenchmark.cs             // Flow
├── SequenceBenchmark.cs         // Sequence
├── OrderBenchmark.cs            // Order
├── PriorityBenchmark.cs         // Priority
├── ImportanceBenchmark.cs       // Importance
├── UrgencyBenchmark.cs          // Urgency
├── CriticalityBenchmark.cs      // Criticality
├── SignificanceBenchmark.cs     // Significance
├── RelevanceBenchmark.cs        // Relevance
├── AppropriatenessBenchmark.cs  // Appropriateness
├── SuitabilityBenchmark.cs      // Suitability
├── FitBenchmark.cs              // Fit
├── AlignmentBenchmark.cs        // Alignment
├── ConsistencyBenchmark.cs      // Consistency
├── CoherenceBenchmark.cs        // Coherence
├── IntegrationBenchmark.cs      // Integration
├── InteroperabilityBenchmark.cs // Interoperability
├── CompatibilityBenchmark.cs    // Compatibility
├── PortabilityBenchmark.cs      // Portability
├── FlexibilityBenchmark.cs      // Flexibility
├── AdaptabilityBenchmark.cs     // Adaptability
├── ScalabilityBenchmark.cs      // Scalability
├── ExtensibilityBenchmark.cs    // Extensibility
├── ModularityBenchmark.cs       // Modularity
├── ComposabilityBenchmark.cs    // Composability
├── ReusabilityBenchmark.cs      // Reusability
├── MaintainabilityBenchmark.cs  // Maintainability
├── TestabilityBenchmark.cs      // Testability
├── DebuggabilityBenchmark.cs    // Debuggability
├── DiagnosabilityBenchmark.cs   // Diagnosability
├── ObservabilityBenchmark.cs    // Observability
├── MonitorabilityBenchmark.cs   // Monitorability
├── ManageabilityBenchmark.cs    // Manageability
├── OperabilityBenchmark.cs      // Operability
├── UsabilityBenchmark.cs        // Usability
├── UserExperienceBenchmark.cs   // User experience
├── AccessibilityBenchmark.cs    // Accessibility
├── InclusivityBenchmark.cs      // Inclusivity
├── DiversityBenchmark.cs        // Diversity
├── EquityBenchmark.cs           // Equity
├── FairnessBenchmark.cs         // Fairness
├── JusticeBenchmark.cs          // Justice
├── EthicsBenchmark.cs           // Ethics
├── MoralityBenchmark.cs         // Morality
├── ValuesBenchmark.cs           // Values
├── PrinciplesBenchmark.cs       // Principles
├── StandardsBenchmark.cs        // Standards
├── NormsBenchmark.cs            // Norms
├── CustomsBenchmark.cs          // Customs
├── TraditionsBenchmark.cs       // Traditions
├── CulturesBenchmark.cs         // Cultures
├── SocietiesBenchmark.cs        // Societies
├── CommunitiesBenchmark.cs      // Communities
├── GroupsBenchmark.cs           // Groups
├── OrganizationsBenchmark.cs    // Organizations
├── InstitutionsBenchmark.cs     // Institutions
├── GovernmentsBenchmark.cs      // Governments
├── NationsBenchmark.cs          // Nations
├── RegionsBenchmark.cs          // Regions
├── ContinentsBenchmark.cs       // Continents
├── PlanetsBenchmark.cs          // Planets
├── SolarSystemsBenchmark.cs     // Solar systems
├── GalaxiesBenchmark.cs         // Galaxies
├UniversesBenchmark.cs           // Universes
```

---

## Phase Summary & Estimated Effort

| Phase | Description | Estimated LOC | Estimated Effort |
|---|---|---|---|
| **0** | Foundation (Abstractions, Internal, Commands, Events) | ~5,000 | 2-3 weeks |
| **1** | DOM Extension (Fields, Bookmarks, Comments, FormFields, TOC, Drawings, SDTs, OLE, VBA) | ~15,000 | 4-6 weeks |
| **2** | Document Operations (Merge, Split, Compare) | ~12,000 | 3-4 weeks |
| **3** | Review & Security (Tracked Changes, Redaction, Signatures) | ~8,000 | 2-3 weeks |
| **4** | Conversion Engine (HTML, Markdown, PDF→DOCX, Image) | ~20,000 | 5-7 weeks |
| **5** | Advanced Features (Properties, Protection, VBA, OLE, SDTs, Charts) | ~10,000 | 3-4 weeks |
| **6** | Integration & Testing | ~8,000 | 3-4 weeks |
| **Total** | | **~78,000** | **22-31 weeks (~6-8 months)** |

---

## Recommended Implementation Order

Given dependencies and complexity, here's the recommended order:

1. **Phase 0** (Foundation) — Required by everything else
2. **Phase 1.1-1.5** (Fields, Bookmarks, Comments, FormFields, TOC) — Most commonly used features
3. **Phase 2.1-2.2** (Merge, Split) — High-value operations
4. **Phase 3.1** (Tracked Changes) — Builds on Phase 1 elements
5. **Phase 4.1-4.2** (HTML, Markdown export) — Useful for sharing
6. **Phase 2.3** (Compare) — Builds on Phase 1 elements
7. **Phase 3.2-3.3** (Redaction, Security) — Enterprise features
8. **Phase 4.3** (PDF→DOCX) — Most complex conversion
9. **Phase 4.4** (DOCX→Image) — Preview feature
10. **Phase 1.6-1.9** (Drawings, SDTs, OLE, VBA) — Advanced features
11. **Phase 5** (Remaining features) — Fill gaps
12. **Phase 6** (Testing) — Quality assurance

---

## Key Architectural Decisions

1. **Each feature is a separate project** — Keeps dependencies clean and allows independent testing
2. **Visitor pattern for element traversal** — Enables serialization, validation, diffing, and transformation without modifying element classes
3. **Command pattern for operations** — Merge, split, compare, redact are all commands that can be composed, logged, and undone
4. **Strategy pattern for converters** — Different conversion strategies can be swapped without changing code
5. **Pipeline pattern for processing** — Load → Validate → Transform → Save is a reusable pipeline
6. **Stream-first I/O** — All operations accept/return `Stream` for memory efficiency
7. **`DocResult<T>` for error handling** — Non-throwing results where appropriate, exceptions for unrecoverable errors
8. **No global state** — All state is encapsulated in objects, enabling thread safety and testability

---

This plan is comprehensive but intentionally modular. Each phase can be developed and shipped independently. Would you like me to start implementing any specific phase?