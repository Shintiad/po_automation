If Not IsObject(application) Then
   Set SapGuiAuto  = GetObject("SAPGUI")
   Set application = SapGuiAuto.GetScriptingEngine
End If
If Not IsObject(connection) Then
   Set connection = application.Children(0)
End If
If Not IsObject(session) Then
   Set session    = connection.Children(0)
End If
If IsObject(WScript) Then
   WScript.ConnectObject session,     "on"
   WScript.ConnectObject application, "on"
End If
session.findById("wnd[0]").maximize
session.findById("wnd[0]/shellcont/shell/shellcont[1]/shell[0]").pressContextButton "SELECT"
session.findById("wnd[0]/shellcont/shell/shellcont[1]/shell[0]").selectContextMenuItem "0050560105651FE1868BAB751C15384ENEW:REQ_QUERY"
session.findById("wnd[0]/usr/chkP_QERLBA").selected = true
session.findById("wnd[0]/usr/chkP_QFREIG").selected = true
session.findById("wnd[0]/usr/chkP_QFREIG").setFocus
