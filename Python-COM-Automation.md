# Component Object Model
The [Component Object Model (COM)](https://msdn.microsoft.com/en-us/library/windows/desktop/ms694363(v=vs.85).aspx) provides a language neutral API to interact with software installed on the computer. The Python win32com library can be used to access COM functionality. COM functionality for many programs such as Microsoft Excel or Word is installed by default. An example of this is found on the [Quick Start to Client Side COM and Python](http://docs.activestate.com/activepython/3.3/pywin32/html/com/win32com/HTML/QuickStartClientCom.html) guide. <br>
```python
import win32com.client
w=win32com.client.Dispatch("Word.Application")
w.Visible=1
print(w)
```