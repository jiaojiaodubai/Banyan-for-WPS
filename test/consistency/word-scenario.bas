Option Explicit

' ============================================================================
' Module  : word-scenario
' Purpose : Build the cross-host consistency scenarios (A-E) on the Word (VBA)
'           side and dump the created fields as normalized JSON, so that
'           test/consistency/compare.mjs in the WPS repo can diff them against
'           the WPS output of the same scenarios.
'
' Entry point:
'   RunConsistencyScenario(outputPath, scenarioDataPath) As String
'     - scenarioDataPath: test/consistency/scenario-data.json (shared input)
'     - outputPath:       where to write the JSON (UTF-8); the JSON text is
'                         also returned so the runner can print/keep it.
'
' Scenario inputs (ids, rich text marks, references, bibliography lines) are
' read from the shared scenario-data.json, NOT duplicated here: both hosts must
' create their fields from the exact same input data.
'
' Keep this module ASCII-only. The Word repo's import helper re-encodes .bas
' files into the VBE's ANSI/GBK code page before importing them, so non-ASCII
' literals are unnecessary risk; localized text comes from scenario-data.json.
'
' Scenarios run sequentially in the temporary document and clean up every
' object they created, so each scenario starts from the same empty fixture:
'   A. in-text citation create
'   B. footnote note citation create (custom reference "1" + annotation)
'   C. endnote note citation create (custom reference "1" + annotation)
'   D. note citation rebuild after the reference changes ("1" -> "[42]")
'   E. main-text bibliography block: 1 title + 2 entries
'
' Only public modField/modBibliography helpers are used, i.e. the same API the
' add-in itself uses to create these fields.
' ============================================================================

Private Const CONSISTENCY_SCHEMA_VERSION As Long = 2
Private Const CONSISTENCY_STORY_MAIN_TEXT As String = "mainText"
Private Const CONSISTENCY_STORY_FOOTNOTE As String = "footnote"
Private Const CONSISTENCY_STORY_ENDNOTE As String = "endnote"
Private Const CONSISTENCY_STORY_ENDNOTE_STORY As String = "endnoteStory"


' --- Entry point -----------------------------------------------------------

Public Function RunConsistencyScenario(ByVal outputPath As String, _
                                       ByVal scenarioDataPath As String) As String
    On Error GoTo ErrHandler

    Dim scenarioData As Object
    Set scenarioData = ConsistencyReadJsonFile(scenarioDataPath)
    If scenarioData Is Nothing Then
        ConsistencyFail "Could not read scenario data JSON: " & scenarioDataPath
    End If

    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.Text = DictKeyString(scenarioData, "fixtureText")

    Dim scenarioList As Collection
    Set scenarioList = New Collection
    scenarioList.Add ConsistencyScenarioA(scenarioData)
    scenarioList.Add ConsistencyScenarioB(scenarioData)
    scenarioList.Add ConsistencyScenarioC(scenarioData)
    scenarioList.Add ConsistencyScenarioD(scenarioData)
    scenarioList.Add ConsistencyScenarioE(scenarioData)
    scenarioList.Add ConsistencyScenarioF(scenarioData)
    scenarioList.Add ConsistencyScenarioG(scenarioData)

    Dim output As Object
    Set output = New Dictionary
    output("schemaVersion") = CONSISTENCY_SCHEMA_VERSION
    output("host") = "word"
    output("hostVersion") = "Word " & Application.Version
    output("generatedAt") = ConsistencyTimestamp()
    output("fixtureText") = DictKeyString(scenarioData, "fixtureText")
    Set output("scenarios") = scenarioList

    Dim jsonText As String
    jsonText = JsonStringify(output)
    If Len(jsonText) = 0 Then
        ConsistencyFail "JsonStringify returned an empty string."
    End If
    ConsistencyWriteTextFile outputPath, jsonText
    RunConsistencyScenario = jsonText
    Exit Function

ErrHandler:
    RunConsistencyScenario = ""
    Err.Raise Err.Number, "word-scenario.RunConsistencyScenario", Err.Description
End Function


' --- Scenario A: in-text citation ------------------------------------------

Private Function ConsistencyScenarioA(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("A-intext-citation", "in-text citation create")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    Dim citationData As Object
    Set citationData = DictKeyObject(scenarioData, "intextCitation")
    Dim createdField As Field
    Set createdField = FieldCreateIntextCitationAtRange(ConsistencyDocumentEndRange(), citationData)
    If createdField Is Nothing Then
        ConsistencyFail "Scenario A: FieldCreateIntextCitationAtRange returned Nothing."
    End If

    Dim fields As Collection
    Set fields = New Collection
    fields.Add ConsistencyFieldRecord(createdField, CONSISTENCY_STORY_MAIN_TEXT, 0)
    Set scenario("fields") = fields
    Set scenario("notes") = New Collection
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    FieldRemoveFieldSafely createdField
    Set ConsistencyScenarioA = scenario
End Function


' --- Scenario B: footnote note citation ------------------------------------

Private Function ConsistencyScenarioB(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("B-footnote-note-citation", "footnote note citation create")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    Dim citationData As Object
    Set citationData = DictKeyObject(scenarioData, "noteCitationFootnote")
    Dim created As Collection
    Set created = FieldCreateNoteCitationAtRange( _
        ConsistencyDocumentEndRange(), citationData, FIELD_NOTE_KIND_FOOTNOTE)
    If created Is Nothing Then
        ConsistencyFail "Scenario B: FieldCreateNoteCitationAtRange returned Nothing."
    End If

    Dim noteHandle As Object
    Dim citationField As Field
    Set noteHandle = created("note")
    Set citationField = created("field")
    ConsistencyAppendNoteAnnotation citationField, _
        DictKeyString(DictKeyObject(scenarioData, "noteAnnotations"), "footnote")

    Dim fields As Collection
    Set fields = New Collection
    fields.Add ConsistencyFieldRecord(citationField, CONSISTENCY_STORY_FOOTNOTE, 1)
    Set scenario("fields") = fields

    Dim notes As Collection
    Set notes = New Collection
    notes.Add ConsistencyNoteRecord(noteHandle, FIELD_NOTE_KIND_FOOTNOTE, 1)
    Set scenario("notes") = notes
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    FieldRemoveNoteSafely noteHandle
    Set ConsistencyScenarioB = scenario
End Function


' --- Scenario C: endnote note citation -------------------------------------

Private Function ConsistencyScenarioC(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("C-endnote-note-citation", "endnote note citation create")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    Dim citationData As Object
    Set citationData = DictKeyObject(scenarioData, "noteCitationEndnote")
    Dim created As Collection
    Set created = FieldCreateNoteCitationAtRange( _
        ConsistencyDocumentEndRange(), citationData, FIELD_NOTE_KIND_ENDNOTE)
    If created Is Nothing Then
        ConsistencyFail "Scenario C: FieldCreateNoteCitationAtRange returned Nothing."
    End If

    Dim noteHandle As Object
    Dim citationField As Field
    Set noteHandle = created("note")
    Set citationField = created("field")
    ConsistencyAppendNoteAnnotation citationField, _
        DictKeyString(DictKeyObject(scenarioData, "noteAnnotations"), "endnote")

    Dim fields As Collection
    Set fields = New Collection
    fields.Add ConsistencyFieldRecord(citationField, CONSISTENCY_STORY_ENDNOTE, 1)
    Set scenario("fields") = fields

    Dim notes As Collection
    Set notes = New Collection
    notes.Add ConsistencyNoteRecord(noteHandle, FIELD_NOTE_KIND_ENDNOTE, 1)
    Set scenario("notes") = notes
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    FieldRemoveNoteSafely noteHandle
    Set ConsistencyScenarioC = scenario
End Function


' --- Scenario D: note citation rebuild (reference change) ------------------

Private Function ConsistencyScenarioD(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("D-note-citation-rebuild", _
        "note citation rebuild after reference change (1 -> [42])")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    Dim originalData As Object
    Set originalData = DictKeyObject(scenarioData, "noteCitationFootnote")
    Dim created As Collection
    Set created = FieldCreateNoteCitationAtRange( _
        ConsistencyDocumentEndRange(), originalData, FIELD_NOTE_KIND_FOOTNOTE)
    If created Is Nothing Then
        ConsistencyFail "Scenario D: initial FieldCreateNoteCitationAtRange returned Nothing."
    End If

    Dim noteHandle As Object
    Dim citationField As Field
    Set noteHandle = created("note")
    Set citationField = created("field")
    ConsistencyAppendNoteAnnotation citationField, _
        DictKeyString(DictKeyObject(scenarioData, "noteAnnotations"), "footnote")

    Dim rebuiltData As Object
    Set rebuiltData = DictKeyObject(scenarioData, "noteCitationFootnoteRebuilt")
    Dim rebuilt As Collection
    Set rebuilt = FieldRebuildNoteCitationAtRange( _
        noteHandle, citationField, rebuiltData, FIELD_NOTE_KIND_FOOTNOTE)
    If rebuilt Is Nothing Then
        ConsistencyFail "Scenario D: FieldRebuildNoteCitationAtRange returned Nothing."
    End If

    Dim rebuiltNote As Object
    Dim rebuiltField As Field
    Set rebuiltNote = rebuilt("note")
    Set rebuiltField = rebuilt("field")

    Dim fields As Collection
    Set fields = New Collection
    fields.Add ConsistencyFieldRecord(rebuiltField, CONSISTENCY_STORY_FOOTNOTE, 1)
    Set scenario("fields") = fields

    Dim notes As Collection
    Set notes = New Collection
    notes.Add ConsistencyNoteRecord(rebuiltNote, FIELD_NOTE_KIND_FOOTNOTE, 1)
    Set scenario("notes") = notes
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    FieldRemoveNoteSafely rebuiltNote
    Set ConsistencyScenarioD = scenario
End Function


' --- Scenario E: main-text bibliography block ------------------------------

Private Function ConsistencyScenarioE(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("E-bibliography-block", _
        "main-text bibliography block: 1 title + 2 entries")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    Dim createdFields As Collection
    Dim fieldRecords As Collection
    Set createdFields = New Collection
    Set fieldRecords = New Collection
    ConsistencyInsertBibliographyBlock ConsistencyDocumentEndRange(), _
        DictKeyObject(scenarioData, "bibliographyLines"), _
        DictKeyObject(scenarioData, "styles"), _
        CONSISTENCY_STORY_MAIN_TEXT, createdFields, fieldRecords

    Set scenario("fields") = fieldRecords
    Set scenario("notes") = New Collection
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    Dim cleanupIndex As Long
    For cleanupIndex = createdFields.Count To 1 Step -1
        FieldRemoveFieldSafely createdFields(cleanupIndex)
    Next cleanupIndex
    ConsistencyRemoveAddedBookmarks bookmarksBefore

    Set ConsistencyScenarioE = scenario
End Function


' --- Scenario F: endnote-story bibliography block --------------------------

Private Function ConsistencyScenarioF(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("F-endnote-story-bibliography", _
        "endnote-story global bibliography block: 1 title + 2 entries after 2 endnote citations")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    ' 1) Two endnote note citations so the document has an endnote pool.
    Dim citationDataList As Collection
    Set citationDataList = DictKeyObject(scenarioData, "endnoteCitationsForF")
    Dim noteList As Collection
    Dim citationFieldList As Collection
    Set noteList = New Collection
    Set citationFieldList = New Collection

    Dim index As Long
    For index = 1 To citationDataList.Count
        Dim created As Collection
        Set created = FieldCreateNoteCitationAtRange( _
            ConsistencyDocumentEndRange(), citationDataList(index), FIELD_NOTE_KIND_ENDNOTE)
        If created Is Nothing Then
            ConsistencyFail "Scenario F: endnote note citation creation returned Nothing."
        End If
        noteList.Add created("note")
        citationFieldList.Add created("field")
    Next index

    ' 2) Insert the block after the last endnote. Word treats those paragraphs as
    '    part of the last note; this mirrors modBibliography.AddEndnoteGlobalBibliography
    '    (minus the backend request, which is out of scope for a field-level check).
    Dim cursor As Range
    Set cursor = FieldEndnoteStoryEndRange()
    If cursor Is Nothing Then
        ConsistencyFail "Scenario F: FieldEndnoteStoryEndRange returned Nothing."
    End If
    cursor.InsertParagraphAfter
    cursor.Collapse wdCollapseEnd

    Dim blockFields As Collection
    Dim blockRecords As Collection
    Set blockFields = New Collection
    Set blockRecords = New Collection
    ConsistencyInsertBibliographyBlock cursor, _
        DictKeyObject(scenarioData, "bibliographyLinesInEndnoteStory"), _
        DictKeyObject(scenarioData, "styles"), _
        CONSISTENCY_STORY_ENDNOTE_STORY, blockFields, blockRecords

    ' Capture: the two endnote citations first, then the bibliography block.
    Dim fields As Collection
    Set fields = New Collection
    For index = 1 To citationFieldList.Count
        fields.Add ConsistencyFieldRecord(citationFieldList(index), CONSISTENCY_STORY_ENDNOTE, index)
    Next index
    For index = 1 To blockRecords.Count
        fields.Add blockRecords(index)
    Next index
    Set scenario("fields") = fields

    Dim notes As Collection
    Set notes = New Collection
    For index = 1 To noteList.Count
        notes.Add ConsistencyNoteRecord(noteList(index), FIELD_NOTE_KIND_ENDNOTE, index)
    Next index
    Set scenario("notes") = notes
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    ' Cleanup: block fields, then bookmarks, then the endnotes (reverse order).
    Dim cleanupIndex As Long
    For cleanupIndex = blockFields.Count To 1 Step -1
        FieldRemoveFieldSafely blockFields(cleanupIndex)
    Next cleanupIndex
    ConsistencyRemoveAddedBookmarks bookmarksBefore
    For cleanupIndex = noteList.Count To 1 Step -1
        FieldRemoveNoteSafely noteList(cleanupIndex)
    Next cleanupIndex

    Set ConsistencyScenarioF = scenario
End Function


' --- Scenario G: Zotero note field -> Banyan note citation ----------------

Private Function ConsistencyScenarioG(ByVal scenarioData As Object) As Object
    Dim scenario As Object
    Set scenario = ConsistencyNewScenario("G-zotero-note-conversion", _
        "Zotero note field converted in place to a Banyan note citation (annotation kept)")

    Dim bookmarksBefore As Object
    Set bookmarksBefore = ConsistencyBookmarkSnapshot()

    Dim annotationFootnote As String
    Dim annotationEndnote As String
    annotationFootnote = DictKeyString(DictKeyObject(scenarioData, "noteAnnotations"), "footnote")
    annotationEndnote = DictKeyString(DictKeyObject(scenarioData, "noteAnnotations"), "endnote")
    Dim zoteroCodes As Object
    Set zoteroCodes = DictKeyObject(scenarioData, "zoteroCitations")

    ' --- footnote: Zotero field + user annotation, converted in place --------
    Dim footnotePair As Collection
    Set footnotePair = ConsistencyCreateZoteroNote(FIELD_NOTE_KIND_FOOTNOTE, "1", _
        DictKeyString(zoteroCodes, "footnote"), annotationFootnote)
    Dim footnoteNote As Object
    Dim footnoteZoteroField As Field
    Set footnoteNote = footnotePair("note")
    Set footnoteZoteroField = footnotePair("field")
    If Not ReplaceZoteroFieldInNote(footnoteNote, footnoteZoteroField, _
        DictKeyObject(scenarioData, "noteCitationConvertedFootnote"), FIELD_NOTE_KIND_FOOTNOTE) Then
        ConsistencyFail "Scenario G: ReplaceZoteroFieldInNote (footnote) returned False."
    End If
    Dim footnoteCitationField As Field
    Set footnoteCitationField = ConsistencyFindCitationFieldInNote(footnoteNote)
    If footnoteCitationField Is Nothing Then
        ConsistencyFail "Scenario G: converted footnote field not found."
    End If

    ' --- endnote: same conversion on the endnote side ------------------------
    Dim endnotePair As Collection
    Set endnotePair = ConsistencyCreateZoteroNote(FIELD_NOTE_KIND_ENDNOTE, "1", _
        DictKeyString(zoteroCodes, "endnote"), annotationEndnote)
    Dim endnoteNote As Object
    Dim endnoteZoteroField As Field
    Set endnoteNote = endnotePair("note")
    Set endnoteZoteroField = endnotePair("field")
    If Not ReplaceZoteroFieldInNote(endnoteNote, endnoteZoteroField, _
        DictKeyObject(scenarioData, "noteCitationConvertedEndnote"), FIELD_NOTE_KIND_ENDNOTE) Then
        ConsistencyFail "Scenario G: ReplaceZoteroFieldInNote (endnote) returned False."
    End If
    Dim endnoteCitationField As Field
    Set endnoteCitationField = ConsistencyFindCitationFieldInNote(endnoteNote)
    If endnoteCitationField Is Nothing Then
        ConsistencyFail "Scenario G: converted endnote field not found."
    End If

    Dim fields As Collection
    Set fields = New Collection
    fields.Add ConsistencyFieldRecord(footnoteCitationField, CONSISTENCY_STORY_FOOTNOTE, 1)
    fields.Add ConsistencyFieldRecord(endnoteCitationField, CONSISTENCY_STORY_ENDNOTE, 1)
    Set scenario("fields") = fields

    Dim notes As Collection
    Set notes = New Collection
    notes.Add ConsistencyNoteRecord(footnoteNote, FIELD_NOTE_KIND_FOOTNOTE, 1)
    notes.Add ConsistencyNoteRecord(endnoteNote, FIELD_NOTE_KIND_ENDNOTE, 1)
    Set scenario("notes") = notes
    Set scenario("bookmarks") = ConsistencyAddedBookmarks(bookmarksBefore)
    Set scenario("totals") = ConsistencyTotals()

    FieldRemoveNoteSafely footnoteNote
    FieldRemoveNoteSafely endnoteNote

    Set ConsistencyScenarioG = scenario
End Function


' --- Bibliography / Zotero fixture helpers --------------------------------

' Insert one bibliography block (title + entries) starting at startCursor.
' Mirrors modBibliography.InsertBibliography: ADDIN field + Field.Data + paragraph
' style + bookmark per entry + a paragraph mark between lines.
Private Sub ConsistencyInsertBibliographyBlock(ByVal startCursor As Range, _
                                              ByVal lines As Collection, _
                                              ByVal styleNames As Object, _
                                              ByVal storyName As String, _
                                              ByRef outFields As Collection, _
                                              ByRef outRecords As Collection)
    Dim cursor As Range
    Set cursor = startCursor.Duplicate

    Dim lineIndex As Long
    For lineIndex = 1 To lines.Count
        Dim lineData As Object
        Set lineData = lines(lineIndex)

        Dim lineField As Field
        Set lineField = FieldCreateRawAddinField( _
            cursor, FieldBibliographyCode(DictKeyString(lineData, "id")))
        If lineField Is Nothing Then
            ConsistencyFail "Bibliography field creation returned Nothing for line " & CStr(lineIndex) & "."
        End If
        FieldWriteData lineField, lineData

        Dim styleName As String
        If DictKeyString(lineData, "type") = "bibliography-title" Then
            styleName = DictKeyString(styleNames, "bibliographyTitle")
        Else
            styleName = DictKeyString(styleNames, "bibliographyEntry")
        End If
        FieldRenderStyledFieldWithStyle lineField, styleName, wdStyleTypeParagraph, _
            DictKeyObject(lineData, "content")
        If DictKeyString(lineData, "type") = "bibliography-entry" Then
            FieldAddBookmarkToField lineField, _
                FieldGetBibliographyBookmarkName(DictKeyString(lineData, "id"))
        End If

        outFields.Add lineField
        outRecords.Add ConsistencyFieldRecord(lineField, storyName, 0)

        Dim afterRange As Range
        Set afterRange = lineField.Result.Duplicate
        afterRange.Collapse wdCollapseEnd
        If lineIndex < lines.Count Then
            afterRange.InsertParagraphAfter
            afterRange.Collapse wdCollapseEnd
        End If
        cursor.SetRange afterRange.Start, afterRange.End
    Next lineIndex
End Sub

' Create a footnote/endnote whose body is a Zotero ADDIN field followed by the
' user annotation. Returns {note, field}; scenario G converts the field in place.
Private Function ConsistencyCreateZoteroNote(ByVal noteKind As String, _
                                             ByVal referenceText As String, _
                                             ByVal zoteroCode As String, _
                                             ByVal annotationText As String) As Collection
    Dim note As Object
    If noteKind = FIELD_NOTE_KIND_ENDNOTE Then
        Set note = ActiveDocument.Endnotes.Add(ConsistencyDocumentEndRange(), referenceText)
    Else
        Set note = ActiveDocument.Footnotes.Add(ConsistencyDocumentEndRange(), referenceText)
    End If
    If note Is Nothing Then
        ConsistencyFail "Could not create the Zotero " & noteKind & " note."
    End If

    Dim noteStart As Range
    Set noteStart = note.Range.Duplicate
    noteStart.Collapse wdCollapseStart
    Dim zoteroField As Field
    Set zoteroField = FieldCreateRawAddinField(noteStart, zoteroCode)
    If zoteroField Is Nothing Then
        ConsistencyFail "Could not create the Zotero field in a " & noteKind & " note."
    End If

    Dim wholeRange As Range
    Set wholeRange = zoteroField.Code.Duplicate
    wholeRange.SetRange zoteroField.Code.Start - 1, zoteroField.Result.End + 1
    wholeRange.Collapse wdCollapseEnd
    wholeRange.InsertAfter annotationText

    Dim result As Collection
    Set result = New Collection
    result.Add note, "note"
    result.Add zoteroField, "field"
    Set ConsistencyCreateZoteroNote = result
End Function

' First Banyan citation field inside a note (the conversion product of G).
Private Function ConsistencyFindCitationFieldInNote(ByVal noteHandle As Object) As Field
    Dim noteFields As Fields
    Set noteFields = noteHandle.Range.Fields
    Dim fieldIndex As Long
    For fieldIndex = 1 To noteFields.Count
        Dim noteField As Field
        Set noteField = noteFields(fieldIndex)
        If noteField.Type = wdFieldAddin Then
            If FieldHasCodeKind(noteField, FIELD_KIND_CITATION) Then
                Set ConsistencyFindCitationFieldInNote = noteField
                Exit Function
            End If
        End If
    Next fieldIndex
End Function



' --- Scenario plumbing -----------------------------------------------------

Private Function ConsistencyNewScenario(ByVal scenarioName As String, _
                                        ByVal scenarioTitle As String) As Object
    Dim scenario As Object
    Set scenario = New Dictionary
    scenario("name") = scenarioName
    scenario("title") = scenarioTitle
    Set ConsistencyNewScenario = scenario
End Function

Private Function ConsistencyFieldRecord(ByVal sourceField As Field, _
                                        ByVal storyName As String, _
                                        ByVal storyIndex As Long) As Object
    Dim fieldRecord As Object
    Set fieldRecord = New Dictionary
    fieldRecord("story") = storyName
    fieldRecord("storyIndex") = storyIndex
    fieldRecord("code") = ConsistencyNormalizeFieldCode(sourceField.Code.Text)
    fieldRecord("codeRaw") = sourceField.Code.Text

    Dim parsedKind As String
    Dim parsedId As String
    If FieldParseCode(sourceField.Code.Text, parsedKind, parsedId) Then
        fieldRecord("kind") = parsedKind
        fieldRecord("id") = parsedId
    Else
        fieldRecord("kind") = "unknown"
        fieldRecord("id") = ""
    End If

    Dim parsedData As Object
    Set parsedData = ConsistencyReadFieldData(sourceField)
    If parsedData Is Nothing Then
        fieldRecord("data") = Null
    Else
        Set fieldRecord("data") = parsedData
    End If

    fieldRecord("resultText") = ConsistencyNormalizeText(sourceField.Result.Text)
    fieldRecord("styleName") = ConsistencyStyleNameOf(sourceField)
    fieldRecord("storyType") = sourceField.Result.StoryType
    Set ConsistencyFieldRecord = fieldRecord
End Function

Private Function ConsistencyNoteRecord(ByVal noteHandle As Object, _
                                       ByVal noteKind As String, _
                                       ByVal storyIndex As Long) As Object
    Dim noteRecord As Object
    Set noteRecord = New Dictionary
    noteRecord("kind") = noteKind
    noteRecord("storyIndex") = storyIndex
    noteRecord("referenceText") = ConsistencyNormalizeText(noteHandle.Reference.Text)
    noteRecord("referenceStoryType") = noteHandle.Reference.StoryType
    noteRecord("bodyText") = ConsistencyNormalizeText(noteHandle.Range.Text)
    noteRecord("fieldCount") = noteHandle.Range.Fields.Count
    Set ConsistencyNoteRecord = noteRecord
End Function

Private Function ConsistencyTotals() As Object
    Dim totals As Object
    Set totals = New Dictionary
    totals("mainTextFields") = ConsistencyBanyanFieldTotal(ActiveDocument.Content.Fields)
    totals("footnoteCount") = ActiveDocument.Footnotes.Count
    totals("endnoteCount") = ActiveDocument.Endnotes.Count
    totals("footnoteFields") = ConsistencyNoteFieldTotal(False)
    totals("endnoteFields") = ConsistencyNoteFieldTotal(True)
    totals("bookmarks") = ConsistencyVisibleBookmarkCount()
    Set ConsistencyTotals = totals
End Function

' Count only Banyan ADDIN fields. Word stores rich-text links as nested
' HYPERLINK fields inside the result range; that host-side representation is
' not part of the Banyan product and may differ between Word and WPS.
Private Function ConsistencyBanyanFieldTotal(ByVal fieldsCollection As Fields) As Long
    Dim banyanTotal As Long
    Dim fieldIndex As Long
    For fieldIndex = 1 To fieldsCollection.Count
        Dim inspectedField As Field
        Set inspectedField = fieldsCollection(fieldIndex)
        If FieldHasCodeKind(inspectedField, FIELD_KIND_CITATION) Then
            banyanTotal = banyanTotal + 1
        ElseIf FieldHasCodeKind(inspectedField, FIELD_KIND_BIBLIOGRAPHY) Then
            banyanTotal = banyanTotal + 1
        ElseIf FieldHasCodeKind(inspectedField, FIELD_KIND_CHAPTER) Then
            banyanTotal = banyanTotal + 1
        End If
    Next fieldIndex
    ConsistencyBanyanFieldTotal = banyanTotal
End Function

Private Function ConsistencyNoteFieldTotal(ByVal useEndnotes As Boolean) As Long
    Dim fieldTotal As Long
    Dim noteIndex As Long
    If useEndnotes Then
        For noteIndex = 1 To ActiveDocument.Endnotes.Count
            fieldTotal = fieldTotal + ConsistencyBanyanFieldTotal(ActiveDocument.Endnotes(noteIndex).Range.Fields)
        Next noteIndex
    Else
        For noteIndex = 1 To ActiveDocument.Footnotes.Count
            fieldTotal = fieldTotal + ConsistencyBanyanFieldTotal(ActiveDocument.Footnotes(noteIndex).Range.Fields)
        Next noteIndex
    End If
    ConsistencyNoteFieldTotal = fieldTotal
End Function

Private Function ConsistencyVisibleBookmarkCount() As Long
    Dim visibleCount As Long
    Dim bookmarkIndex As Long
    Dim nameText As String
    For bookmarkIndex = 1 To ActiveDocument.Bookmarks.Count
        nameText = ActiveDocument.Bookmarks(bookmarkIndex).Name
        If Left$(nameText, 1) <> "_" Then visibleCount = visibleCount + 1
    Next bookmarkIndex
    ConsistencyVisibleBookmarkCount = visibleCount
End Function

Private Function ConsistencyBookmarkSnapshot() As Object
    Dim snapshot As Object
    Set snapshot = New Dictionary
    Dim bookmarkIndex As Long
    Dim nameText As String
    For bookmarkIndex = 1 To ActiveDocument.Bookmarks.Count
        nameText = ActiveDocument.Bookmarks(bookmarkIndex).Name
        If Left$(nameText, 1) <> "_" Then snapshot(nameText) = True
    Next bookmarkIndex
    Set ConsistencyBookmarkSnapshot = snapshot
End Function

Private Function ConsistencyAddedBookmarks(ByVal beforeNames As Object) As Collection
    Dim added As Collection
    Set added = New Collection
    Dim bookmarkIndex As Long
    Dim nameText As String
    For bookmarkIndex = 1 To ActiveDocument.Bookmarks.Count
        nameText = ActiveDocument.Bookmarks(bookmarkIndex).Name
        If Left$(nameText, 1) <> "_" Then
            If Not beforeNames.Exists(nameText) Then added.Add nameText
        End If
    Next bookmarkIndex
    Set ConsistencyAddedBookmarks = added
End Function

Private Sub ConsistencyRemoveAddedBookmarks(ByVal beforeNames As Object)
    Dim bookmarkIndex As Long
    Dim nameText As String
    For bookmarkIndex = ActiveDocument.Bookmarks.Count To 1 Step -1
        nameText = ActiveDocument.Bookmarks(bookmarkIndex).Name
        If Left$(nameText, 1) <> "_" Then
            If Not beforeNames.Exists(nameText) Then
                ActiveDocument.Bookmarks(bookmarkIndex).Delete
            End If
        End If
    Next bookmarkIndex
End Sub

' Insert the user annotation immediately after the whole citation field (inside
' the note body) so the annotation survives a note rebuild in scenario D.
Private Sub ConsistencyAppendNoteAnnotation(ByVal citationField As Field, _
                                           ByVal annotationText As String)
    If Len(annotationText) = 0 Then Exit Sub
    Dim wholeRange As Range
    Set wholeRange = citationField.Code.Duplicate
    wholeRange.SetRange citationField.Code.Start - 1, citationField.Result.End + 1
    wholeRange.Collapse wdCollapseEnd
    wholeRange.InsertAfter annotationText
End Sub

Private Function ConsistencyDocumentEndRange() As Range
    Dim endRange As Range
    Set endRange = ActiveDocument.Content.Duplicate
    endRange.Collapse wdCollapseEnd
    Set ConsistencyDocumentEndRange = endRange
End Function

Private Function ConsistencyReadFieldData(ByVal sourceField As Field) As Object
    On Error GoTo ErrHandler
    Dim dataText As String
    dataText = CStr(sourceField.Data)
    If Len(dataText) = 0 Then Exit Function
    Dim parsedData As Object
    Set parsedData = JsonParse(dataText)
    If parsedData Is Nothing Then Exit Function
    Set ConsistencyReadFieldData = parsedData
    Exit Function
ErrHandler:
    Set ConsistencyReadFieldData = Nothing
End Function

Private Function ConsistencyStyleNameOf(ByVal sourceField As Field) As String
    On Error GoTo ErrHandler
    ConsistencyStyleNameOf = sourceField.Result.Style.NameLocal
    Exit Function
ErrHandler:
    ConsistencyStyleNameOf = ""
End Function

' " ADDIN BANYAN_CITATION <id> " -> "BANYAN_CITATION <id>", whitespace squeezed.
Private Function ConsistencyNormalizeFieldCode(ByVal codeText As String) As String
    Dim code As String
    code = Trim$(codeText)
    If StrComp(Left$(code, 6), "ADDIN ", vbTextCompare) = 0 Then
        code = Trim$(Mid$(code, 7))
    End If
    Do While InStr(code, "  ") > 0
        code = Replace(code, "  ", " ")
    Loop
    ConsistencyNormalizeFieldCode = code
End Function

' Strip story/field control characters and squeeze whitespace. Automatic note
' numbering marks, paragraph marks and cell marks are host artifacts and are
' deliberately not part of the comparison (same policy as compare.mjs).
Private Function ConsistencyNormalizeText(ByVal value As String) As String
    Dim normalized As String
    normalized = value
    normalized = Replace(normalized, vbCr, " ")
    normalized = Replace(normalized, vbLf, " ")
    normalized = Replace(normalized, vbTab, " ")
    normalized = Replace(normalized, Chr$(0), "")
    normalized = Replace(normalized, Chr$(1), "")
    normalized = Replace(normalized, Chr$(2), "")
    normalized = Replace(normalized, Chr$(5), "")
    normalized = Replace(normalized, Chr$(7), "")
    Do While InStr(normalized, "  ") > 0
        normalized = Replace(normalized, "  ", " ")
    Loop
    ConsistencyNormalizeText = Trim$(normalized)
End Function

Private Function ConsistencyTimestamp() As String
    ConsistencyTimestamp = Format$(Now, "yyyy-mm-dd") & "T" & Format$(Now, "hh:nn:ss")
End Function

Private Function ConsistencyReadJsonFile(ByVal filePath As String) As Object
    On Error GoTo ErrHandler
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    Dim jsonText As String
    jsonText = stream.ReadText(-1)
    stream.Close
    Set ConsistencyReadJsonFile = JsonParse(jsonText)
    Exit Function
ErrHandler:
    Set ConsistencyReadJsonFile = Nothing
End Function

Private Sub ConsistencyWriteTextFile(ByVal filePath As String, ByVal jsonText As String)
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText jsonText
    stream.SaveToFile filePath, 2
    stream.Close
End Sub

Private Sub ConsistencyFail(ByVal messageText As String)
    Err.Raise vbObjectError + 1000, "word-scenario", messageText
End Sub
