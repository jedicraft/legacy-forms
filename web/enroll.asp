<%@ Language="VBScript" %>
<%
' Production URL (still live): https://intranet.aperture-labs.local/legacy/enroll.asp
'
' IIS hosts this Classic ASP page and loads the VB6 COM DLL built from
' legacy-vb6/modEnrollment.bas (ProgID: ApertureLegacy.Enrollment).
' Every field below is attacker-controlled over the public intranet form.

Option Explicit

Dim userName, notes
Dim enrollment

If UCase(Request.ServerVariables("REQUEST_METHOD")) = "POST" Then
    userName = Request.Form("userName")
    notes = Request.Form("notes")

    ' REACHABLE ENTRY POINT: untrusted HTTP POST flows directly into the same
    ' ProcessEnrollmentForm() routine documented in modEnrollment.bas.
    Set enrollment = Server.CreateObject("ApertureLegacy.Enrollment")
    enrollment.ProcessEnrollmentForm userName, notes

    Response.Write "<p>Enrollment received for " & Server.HTMLEncode(userName) & ".</p>"
    Response.Write "<p><a href=""enroll.asp"">Submit another</a></p>"
    Response.End
End If
%>
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>Aperture Labs — Legacy Enrollment</title>
</head>
<body>
  <h1>Test Subject Enrollment (Legacy)</h1>
  <p>This form is still served in production via IIS Classic ASP.</p>
  <form method="post" action="enroll.asp">
    <label>
      Subject ID<br />
      <input type="text" name="userName" maxlength="64" />
    </label>
    <br /><br />
    <label>
      Notes<br />
      <textarea name="notes" rows="6" cols="60"></textarea>
    </label>
    <br /><br />
    <button type="submit">Submit Enrollment</button>
  </form>
</body>
</html>
