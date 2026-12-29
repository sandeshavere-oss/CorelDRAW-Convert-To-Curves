# CorelDRAW X9 (19): Find and Convert Hidden Text to Curves

**Problem:** After converting all text to curves, Select All > Text finds nothing and Find and Replace finds no text, but File > Document Properties still shows text in the file.

**Cause:** Some text objects are in places Select All can't reach, such as locked objects, hidden or non-editable layers, other pages, the Master Page, PowerClips, effects, or empty text objects.

---

## Step 1: Unlock everything

1. Press **Ctrl + A** to select all.
2. Go to **Object > Lock > Unlock All**.
3. Try **Edit > Select All > Text** again.

## Step 2: Check layers and pages

1. Open **Window > Dockers > Objects**.
2. Make every layer **visible** and **editable**.
3. Expand **Master Page** and check its layers (Master Layer, Desktop Layer, Guides).
4. Check every page, one by one.

## Step 3: Check PowerClips

1. **Ctrl + click** a PowerClip container to go inside it.
2. Select the text and press **Ctrl + Q** (Convert to Curves).
3. Exit with **Ctrl + click** on an empty area, or right-click > **Finish Editing This Level**.
4. Repeat for every PowerClip.

## Step 4: Look for empty text objects

A stray click with the Text tool can leave an invisible, empty text object.

1. Switch to **View > Wireframe** to see tiny or empty objects.
2. Find them in the Objects docker and delete them.

## Step 5: Check effects

Text used inside a Blend, Contour, Extrude or similar effect may stay as text.

1. Select the effect object.
2. Use **Object > Break Apart** (Ctrl + K).
3. Convert the text to curves.

## Step 6: Verify

1. Go to **File > Document Properties**.
2. Check **Text statistics**. It should show no text objects or fonts.

---

## Optional: VBA macro to convert all remaining text

> **Save a copy of your file first.** This macro also unlocks locked objects.

It converts text inside groups, PowerClips and all pages, including the Master Page.

1. Press **Alt + F11** to open the VBA editor.
2. Under **GlobalMacros**, choose **Insert > Module**.
3. Paste the code below.
4. Press **F5** to run.

```vba
Sub ConvertAllText()
    Dim i As Long, n As Long
    For i = 0 To ActiveDocument.Pages.Count
        DoShapes ActiveDocument.Pages(i).Shapes, n
    Next i
    MsgBox n & " text objects converted"
End Sub

Private Sub DoShapes(ss As Shapes, n As Long)
    Dim i As Long, s As Shape, pc As PowerClip
    For i = ss.Count To 1 Step -1
        Set s = ss(i)
        If s.Locked Then s.Locked = False
        If s.Type = cdrGroupShape Then DoShapes s.Shapes, n
        Set pc = Nothing
        On Error Resume Next
        Set pc = s.PowerClip
        On Error GoTo 0
        If Not pc Is Nothing Then DoShapes pc.Shapes, n
        If s.Type = cdrTextShape Then
            s.ConvertToCurves
            n = n + 1
        End If
    Next i
End Sub
```

---

## If it still shows text

Open **File > Document Properties** and note exactly what is listed under **Text statistics** (number of text objects, fonts used). That narrows down where the remaining text is hiding.
