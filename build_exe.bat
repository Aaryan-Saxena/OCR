pyinstaller --name OCRExtractor --noconsole --onefile ^
--add-data "pictures;pictures" ^
--add-data "C:\Users\Aaryan Saxena\.paddlex\official_models;official_models" ^
--add-data "C:\Users\Aaryan Saxena\AppData\Local\Programs\Python\Python310\lib\site-packages\paddlex\configs;paddlex\configs" ^
--add-data "C:\Users\Aaryan Saxena\AppData\Local\Programs\Python\Python310\lib\site-packages\paddle\libs;paddle\libs" ^
--hidden-import paddlex --hidden-import paddleocr --hidden-import fitz --hidden-import cv2 --hidden-import numpy --hidden-import pandas --hidden-import PIL --hidden-import openpyxl --hidden-import openpyxl.styles --hidden-import customtkinter ^
app.py
