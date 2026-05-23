
Dim objoutlook
Dim objOutlookMsg
Dim objNameSpace
Dim objFolder
Dim MyAttachments
Dim i
Dim x

Set objoutlook = CreateObject("outlook.Application")
Set objNameSpace = objoutlook.GetNamespace("MAPI")

Set objFolder = objNameSpace.Folders("email@mycompany.com").Folders("Inbox")

For i = objFolder.Items.Count To 1 Step -1
	
	Set objOutlookMsg = objFolder.Items(i) 
	
	On error resume next
	Set MyAttachments = objOutlookMsg.Attachments
	
	If Err.Number <> 0 Then
		Wscript.Echo "Erro ao ler o email: " & objOutlookMsg.Subject

	else
	
		For x = MyAttachments.Count To 1 Step -1
		
			If (InStr(UCase(MyAttachments.item(x).Filename), "PDF")) Then
			
				MyAttachments.item(x).Delete
				objOutlookMsg.Save
			
			End If

			If (InStr(UCase(MyAttachments.item(x).Filename), "JPG")) Then
			
				MyAttachments.item(x).Delete
				objOutlookMsg.Save
			
			End If

		Next
		
	End If

Next