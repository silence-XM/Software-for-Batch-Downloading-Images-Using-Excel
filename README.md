# Software-for-Batch-Downloading-Images-Using-Excel

This software for batch-downloading images from Excel consists of just two files: an `.exe` file and a `.cs` file.

Following the layout shown in the screenshot—with filenames in column A and images in column B—you can export the images row by row to a folder of your choice. I have developed this small Windows utility and verified it using a sample spreadsheet.

Save your Excel workbook as an `.xlsx` or `.xlsm` file. Keep the header row in row 1, and enter the filenames and images starting from row 2.
Double-click the `.exe` file, then select your Excel file, the specific worksheet, and the destination folder.
Click "Export Images." If both images are in PNG format, the two rows shown in your screenshot will be saved as `USAN1125924.png` and `USAN1125925.png`. The tool preserves the original image format stored in the workbook. If a filename conflict occurs, the tool will automatically append `_2`, `_3`, etc., and list any skipped rows within the application window.
Regarding image placement: Images embedded directly within cells can be exported as-is. For floating images, the tool associates them with the cell containing their top-left corner; therefore, please ensure the top-left corner of each image is positioned within column B of the corresponding row. If column B contains a URL or an `=IMAGE()` web formula, the tool will download the image from that link.


使用Excel批量下载图片软件，就俩个文件一个.exe文件，另一个是.cs文件

按截图的排法，A 列填文件名，B 列放图片，就能把图片按行导出到你选的文件夹。
我做了一个 Windows 小工具，已用样表验证。
1. 在 Excel 里保存工作簿为 .xlsx 或 .xlsm。第 1 行保留表头，从第 2 行开始填名称和图片。
2. 双击工具exe文件，选择 Excel 文件、工作表和保存文件夹。
3. 点击 导出图片。如果两张图都是 PNG，你截图里的两行就会保存为 USAN1125924.png 和 USAN1125925.png。
工具会保留工作簿里存储的图片格式。遇到同名文件会自动加 _2、_3，并在窗口里列出跳过的行。

图片位置：单元格内的图片可以直接导出。浮动图片按左上角所在的单元格配对，所以请把左上角放在对应行的 B 列内。若 B 列填的是网址或 =IMAGE() 网络公式，需要按链接下载。
