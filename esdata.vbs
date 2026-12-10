' Endless Sky data format utilities
' -- TomGoodIdea 2026

Option Explicit

' Common type definitions

' A simple dynamic array wrapper.
Class DynArray
	Public storage

	Private Sub Class_Initialize()
		storage = Array
	End Sub

	Public Sub Stub(newBound, newLast)
		ReDim Preserve storage(newBound)
		If IsObject(newLast) Then
			Set storage(newBound) = newLast
		Else
			storage(newBound) = newLast
		End If
	End Sub

	Public Sub Push(what)
		Stub UBound(storage) + 1, what
	End Sub

	Public Sub Pop()
		ReDim Preserve storage(UBound(storage) - 1)
	End Sub

	Public Function GetLast()
		If IsObject(storage(UBound(storage))) Then
			Set GetLast = storage(UBound(storage))
		Else
			GetLast = storage(UBound(storage))
		End If
	End Function

	Public Sub SetLast(what)
		If IsObject(what) Then
			Set storage(UBound(storage)) = what
		Else
			storage(UBound(storage)) = what
		End If
	End Sub
End Class

' A data node holding string tokens and possibly also other data nodes as children.
' See https://github.com/endless-sky/endless-sky/blob/master/source/DataNode.h
Class DataNode
	Public tokens
	Public children

	Private Sub Class_Initialize()
		Set tokens = New DynArray
		Set children = New DynArray
	End Sub
End Class

' Reader

' Parse the given file and return an array of DataNodes.
Function ESDataRead(filename)
	Set ESDataRead = New DynArray
	Dim stream: Set stream = CreateObject("ADODB.Stream")
	With stream
		.CharSet = "utf-8"
		.Open
		.LoadFromFile(filename)
	End With

	Dim char
	' openQuote handles both quotes and comments.
	Dim openQuote
	' Indentation counters
	Dim indents
	Dim foundData
	Dim isFirstDataChar
	' Store the current node and all of its ascendants, with the corresponding indentation depths.
	Dim nodeStack: Set nodeStack = New DynArray
	Dim nodeIndents: Set nodeIndents = New DynArray
	Dim lastToken

	Do Until stream.EOS
		' Parse a single line of data.
		indents = 0
		foundData = False
		isFirstDataChar = True
		openQuote = vbNullChar
		Do
			char = stream.ReadText(1)
			If char = "#" And openQuote = vbNullChar Then
				openQuote = "#"
			End If
			If openQuote <> "#" Then
				If Not foundData Then
					If AscW(char) <= 32 Then
						indents = indents + 1
					Else
						foundData = True
					End If
				End If
				If foundData Then
					' Update current node trackers.
					If isFirstDataChar Then
						isFirstDataChar = False
						Dim newNode: Set newNode = New DataNode
						newNode.tokens.Push("")
						If indents = 0 Then
							ESDataRead.Push(newNode)
							nodeStack.Stub 0, newNode
							nodeIndents.Stub 0, indents
						Else
							Dim newIndex: newIndex = 0
							Dim parent: For Each parent In nodeIndents.storage
								If parent < indents Then
									newIndex = newIndex + 1
								End If
							Next
							nodeStack.storage(newIndex - 1).children.Push(newNode)
							nodeStack.Stub newIndex, newNode
							nodeIndents.Stub newIndex, indents
						End If
					End If
					' Decide what to do with the new character.
					If char = """" Or char = "`" Then
						If openQuote = vbNullChar Then
							openQuote = char
						ElseIf openQuote = char Then
							openQuote = vbNullChar
						Else
							lastToken = nodeStack.storage(UBound(nodeStack.storage)).tokens.GetLast
							nodeStack.storage(UBound(nodeStack.storage)).tokens.SetLast(lastToken & char)
						End If
					ElseIf char <> vbLf Then
						If openQuote = vbNullChar And AscW(char) <= 32 Then
							' If the last token is empty, we already read at least one space after it.
							If Len(nodeStack.storage(UBound(nodeStack.storage)).tokens.GetLast) <> 0 Then
								nodeStack.storage(UBound(nodeStack.storage)).tokens.Push("")
							End If
						Else
							lastToken = nodeStack.storage(UBound(nodeStack.storage)).tokens.GetLast
							nodeStack.storage(UBound(nodeStack.storage)).tokens.SetLast(lastToken & char)
						End If
					End If
				End If
			End If
		Loop Until char = vbLf Or stream.EOS
		' If a leading space was encountered (or the file is written with CRLF), there's an empty token at the end.
		If UBound(nodeStack.storage) >= 0 Then
			If Len(nodeStack.storage(UBound(nodeStack.storage)).tokens.GetLast) = 0 Then
				nodeStack.storage(UBound(nodeStack.storage)).tokens.Pop
			End If
		End If
	Loop

	' Cleanup
	stream.Close
	Set stream = Nothing
End Function

' Writer

' Recursively write a node with its children.
Sub WriteNode(node, baseIndents, stream)
	If UBound(node.tokens.storage) < 0 Then
		' Allow empty nodes for a way to put blank lines in files.
		stream.WriteText(vbLf)
		Exit Sub
	End If
	Dim i

	For i = 1 To baseIndents
		stream.WriteText(vbTab)
	Next

	Dim quote
	Dim tokenBound: tokenBound = UBound(node.tokens.storage)
	For i = 0 To tokenBound
		quote = vbNullChar
		Dim tokenLen: tokenLen = Len(node.tokens.storage(i))
		Dim j: For j = 1 To tokenLen
			Dim char: char = Mid(node.tokens.storage(i), j, 1)
			If char = """" Then
				quote = "`"
				Exit For
			ElseIf AscW(char) <= 32 Then
				quote = """"
			End If
		Next
		If quote <> vbNullChar Then
			stream.WriteText(quote)
		End If
		stream.WriteText(node.tokens.storage(i))
		If quote <> vbNullChar Then
			stream.WriteText(quote)
		End If
		If i <> tokenBound Then
			stream.WriteText(" ")
		End If
	Next
	stream.WriteText(vbLf)

	Dim child: For Each child In node.children.storage
		WriteNode child, baseIndents + 1, stream
	Next
End Sub

' Write the given DynArray of DataNodes to the given file.
Sub ESDataWrite(data, filename)
	Dim stream: Set stream = CreateObject("ADODB.Stream")
	With stream
		.CharSet = "utf-8"
		.Open
	End With

	Dim root: For Each root In data.storage
		WriteNode root, 0, stream
	Next

	' Save the file without BOM and clean up.
	With stream
		.SaveToFile(filename)
		.Position = 3
	End With
	Dim binStream: Set binStream = CreateObject("ADODB.Stream")
	With binStream
		.Type = 1 ' Binary
		.Open
	End With
	stream.CopyTo(binStream)
	stream.Close
	Set stream = Nothing
	binStream.SaveToFile filename, 2 ' Overwrite
	binStream.Close
	Set binStream = Nothing
End Sub
