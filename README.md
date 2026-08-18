

![Alt Text](https://github.com/chetanrakheja/screen-capture-to-document/raw/master/saveScreenshotsToDoc.gif)

# Video Tutorial
[![SaveScreenshot To Document Video](https://img.youtube.com/vi/H-xshi33G7I/0.jpg)](https://www.youtube.com/watch?v=H-xshi33G7I "SaveScreenshot To Document Video")

https://www.youtube.com/watch?v=H-xshi33G7I
# Screen Capture To Document
While Testing sometimes we need to take screenshots and send them to someone maybe as steps to reproduce a bug. It was a very time-consuming process as I had to first take the screenshot and go to word file paste that and then come back again run the application take screenshots to saved to doc and so on, so to decrease my efforts I created a python script that takes a screenshot and saves it to document

### Step 1: 
Download and install Python (v3.7+) on your system from the internet 
While installing make sure to select install pip and app python to path option

### Step 2:
once done run "pip --version" in cmd to confirm the installation
if you find a version of pip than run the following command in cmd to install the dependencies

### Step 3:
Run below command in cmd to install dependencies

**`pip install python-docx PyAutoGUI pynput docx`**

OR
```
pip install python-docx
pip install PyAutoGUI
pip install pynput
pip install docx
```

### Step 4:
save the python script to the location where you want to save the screenshots and document
When run from that path, the script creates a TestingData folder with a date and time name.

### Step 5:
then in cmd go to that path and execute
**`py saveImgToDoc.py`**
this will run the Python script

OR just double click on saveImgToDoc.py program


**whenever you press PrtSc it will save the screenshot to a folder named shots
and to end the program and create the document press "Ctrl_l + Esc"(Left control key + Esc key)**

it will ask of the filename you want to save it as to enter the filename or just click enter, If you have entered the file name it will save as filename.docx otherwise, by default, it will save as testingScreenShots.docx

It will display a location where the screenshot is saved, where documents are saved.

Suggestions are most welcome
Email: rakhejachetan@gmail.com, chetanrakheja@gmail.com

[![gmail badge](https://img.shields.io/badge/mail-rakhejachetan%40gmail.com-red?style=plastic&logo=gmail)](mailto:rakhejachetan@gmail.com?subject=[GitHub]%20screen-capture-to-document) , [![gmail badge](https://img.shields.io/badge/mail-chetanrakheja%40gmail.com-red?style=plastic&logo=gmail)](mailto:chetanrakheja@gmail.com?subject=[GitHub]%20screen-capture-to-document)

LinkedIn: https://www.linkedin.com/in/chetanrakheja/

[![LinkedIn Badge](https://img.shields.io/badge/LinkedIn-Profile-informational?style=flat&logo=linkedin&logoColor=white&color=0D76A8)](https://www.linkedin.com/in/chetanrakheja/)
