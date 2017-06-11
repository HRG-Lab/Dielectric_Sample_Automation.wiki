# Component Object Model
The [Component Object Model (COM)](https://msdn.microsoft.com/en-us/library/windows/desktop/ms694363(v=vs.85).aspx) provides a language neutral API to interact with software installed on the computer. The Python win32com library can be used to access COM functionality. COM functionality for many programs such as Microsoft Excel or Word is installed by default. An example of this is found on the [Quick Start to Client Side COM and Python](http://docs.activestate.com/activepython/3.3/pywin32/html/com/win32com/HTML/QuickStartClientCom.html) guide. <br>
```python
import win32com.client
w=win32com.client.Dispatch("Word.Application")
w.Visible=1
print(w)
```

This example uses creates a win32com client object using the *Dispatch()* function, and sets the *Visible* property to *1*, launching Word. For programs like Word and Excel, there is a large amount of documentation available on how to access COM objects, as well as what functions are available. Many programs aren't as well documented, and in these cases it is often useful to generate Static Dispatch objects. 

## Static Dispatch (or Type Safe) objects
[Static Dispatch objects](http://docs.activestate.com/activepython/3.3/pywin32/html/com/win32com/HTML/QuickStartClientCom.html) involve generating a .py file that contains support for a specific object. With python, this is done by running win32com's *makepy.py* file. In a default Anaconda installation, *makepy.py* is located in 
```
C:\ProgramData\Anaconda3\Lib\site-packages\win32com\client
```
Running *makepy.py* brings up a 