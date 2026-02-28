import sys
import os
import re
import pyperclip
import pypandoc
import markdown
from pathlib import Path
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn

from PyQt6.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout,
                             QTextEdit, QPushButton, QLabel, QFileDialog,
                             QMessageBox, QLineEdit, QSplitter, QFrame,
                             QGroupBox, QCheckBox, QComboBox, QSpinBox,
                             QTabWidget, QFormLayout, QColorDialog, QInputDialog,
                             QDialog, QDialogButtonBox, QRadioButton, QButtonGroup)
from PyQt6.QtGui import QFont, QDesktopServices, QClipboard, QShortcut, QKeySequence
from PyQt6.QtCore import QUrl, Qt, QTimer, QMimeData
from PyQt6.QtWebEngineWidgets import QWebEngineView


# ================================================================
#  HELP CONTENT - BILINGUAL
# ================================================================
HELP_CONTENT = {
    'vi': {
        'title': '📖 Hướng dẫn Sử dụng - AI to Word v6.0',
        'content': """
        <html>
        <head>
            <style>
                body { 
                    font-family: 'Segoe UI', 'Arial', sans-serif; 
                    padding: 30px; 
                    line-height: 1.8;
                    background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
                }
                h1 { 
                    color: #2c3e50; 
                    border-bottom: 3px solid #3498db; 
                    padding-bottom: 10px;
                    text-align: center;
                }
                h2 { 
                    color: #2980b9; 
                    margin-top: 25px;
                    background: #ecf0f1;
                    padding: 10px;
                    border-radius: 5px;
                }
                h3 { 
                    color: #27ae60; 
                    margin-top: 15px;
                }
                .section {
                    background: white;
                    padding: 20px;
                    margin: 15px 0;
                    border-radius: 10px;
                    box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                }
                .highlight { 
                    background: #d4edda; 
                    border-left: 4px solid #28a745; 
                    padding: 15px; 
                    margin: 15px 0;
                    border-radius: 5px;
                }
                .warning { 
                    background: #fff3cd; 
                    border-left: 4px solid #ffc107; 
                    padding: 15px; 
                    margin: 15px 0;
                    border-radius: 5px;
                }
                .info {
                    background: #d1ecf1;
                    border-left: 4px solid #17a2b8;
                    padding: 15px;
                    margin: 15px 0;
                    border-radius: 5px;
                }
                table { 
                    border-collapse: collapse; 
                    width: 100%; 
                    margin: 20px 0;
                    background: white;
                }
                th { 
                    background: #3498db; 
                    color: white; 
                    padding: 12px;
                    font-weight: bold;
                }
                td { 
                    border: 1px solid #ddd; 
                    padding: 12px;
                }
                tr:nth-child(even) { background: #f8f9fa; }
                tr:hover { background: #e9ecef; }
                code {
                    background: #f4f4f4;
                    padding: 3px 8px;
                    border-radius: 3px;
                    font-family: 'Cascadia Code', 'Consolas', monospace;
                    color: #e83e8c;
                }
                pre {
                    background: #2c3e50;
                    color: #ecf0f1;
                    padding: 15px;
                    border-radius: 5px;
                    overflow-x: auto;
                }
                .shortcut {
                    display: inline-block;
                    background: #6c757d;
                    color: white;
                    padding: 3px 8px;
                    border-radius: 3px;
                    font-family: monospace;
                    margin: 0 3px;
                }
                ul, ol {
                    margin: 10px 0;
                    padding-left: 30px;
                }
                li {
                    margin: 8px 0;
                }
            </style>
        </head>
        <body>
            <h1>📖 HƯỚNG DẪN SỬ DỤNG</h1>
            <p style="text-align: center; font-size: 1.1em; color: #7f8c8d;">
                AI to Word Converter v6.0 - Hỗ trợ Định dạng Phong phú
            </p>

            <div class="section">
                <h2>🎯 TỔNG QUAN</h2>
                <p>Công cụ chuyển đổi văn bản từ AI (ChatGPT, Claude...) sang file Word (.docx) 
                với khả năng giữ nguyên định dạng văn bản phong phú (bold, italic, font...).</p>
                
                <div class="highlight">
                    <strong>🆕 TÍNH NĂNG MỚI v6.0:</strong>
                    <ul>
                        <li>✅ <b>Giữ nguyên định dạng</b>: Bold, Italic, Underline, Font</li>
                        <li>✅ <b>Paste Rich Text</b>: Dán từ Word/Web với định dạng</li>
                        <li>✅ <b>Phát hiện tự động</b>: Nhận diện formatting từ clipboard</li>
                        <li>✅ <b>Hỗ trợ HTML</b>: Chuyển đổi với HTML để giữ format tốt hơn</li>
                    </ul>
                </div>
            </div>

            <div class="section">
                <h2>⌨️ PHÍM TẮT</h2>
                <table>
                    <tr>
                        <th>Phím</th>
                        <th>Chức năng</th>
                    </tr>
                    <tr>
                        <td><span class="shortcut">F1</span></td>
                        <td>Hiển thị hướng dẫn này</td>
                    </tr>
                    <tr>
                        <td><span class="shortcut">Ctrl+V</span></td>
                        <td>Dán văn bản thường (không giữ format)</td>
                    </tr>
                    <tr>
                        <td><span class="shortcut">Ctrl+Shift+V</span></td>
                        <td>Dán văn bản với định dạng (Rich Text)</td>
                    </tr>
                    <tr>
                        <td><span class="shortcut">Ctrl+S</span></td>
                        <td>Lưu file Word (cần chọn vị trí trước)</td>
                    </tr>
                </table>
            </div>

            <div class="section">
                <h2>🛠️ CÁC CÔNG CỤ</h2>
                
                <h3>📋 Nút Paste (Dán)</h3>
                <table>
                    <tr>
                        <th>Nút</th>
                        <th>Mô tả</th>
                        <th>Khi nào dùng</th>
                    </tr>
                    <tr>
                        <td><b>📋 Paste</b></td>
                        <td>Dán văn bản thường (plain text)</td>
                        <td>Văn bản không có định dạng đặc biệt</td>
                    </tr>
                    <tr>
                        <td><b>📋+ Paste Rich</b></td>
                        <td>Dán giữ nguyên định dạng (bold, italic, font)</td>
                        <td>Sao chép từ Word, Web có định dạng</td>
                    </tr>
                </table>

                <h3>🔧 Nút Xử lý</h3>
                <ul>
                    <li><b>🧹 Clean AI</b>: Xóa ký tự thừa từ AI (```markdown, ``` ...)</li>
                    <li><b>📐 Fix LaTeX</b>: Chuẩn hóa công thức toán LaTeX</li>
                    <li><b>🔢 Fix MathType</b>: Chuyển đổi ký hiệu MathType → LaTeX</li>
                    <li><b>📊 Fix Tables</b>: Sửa định dạng bảng Markdown</li>
                    <li><b>⚡ PROCESS ALL</b>: Thực hiện tất cả xử lý cùng lúc</li>
                </ul>

                <h3>🗑️ Nút Khác</h3>
                <ul>
                    <li><b>Clear</b>: Xóa toàn bộ nội dung</li>
                    <li><b>🔄</b>: Làm mới preview</li>
                </ul>
            </div>

            <div class="section">
                <h2>✅ QUY TRÌNH SỬ DỤNG</h2>
                
                <div class="info">
                    <h3>📝 Phương pháp 1: Paste Rich Text (Khuyến nghị)</h3>
                    <ol>
                        <li>Copy văn bản có định dạng từ Word/Web/AI</li>
                        <li>Nhấn <b>📋+ Paste Rich</b></li>
                        <li>Kiểm tra "Style info" để xem định dạng được phát hiện</li>
                        <li>Nhấn <b>⚡ PROCESS ALL</b></li>
                        <li>Chọn vị trí lưu → <b>🚀 CONVERT TO WORD</b></li>
                    </ol>
                </div>

                <div class="info">
                    <h3>📄 Phương pháp 2: Paste thường</h3>
                    <ol>
                        <li>Copy văn bản từ AI</li>
                        <li>Nhấn <b>📋 Paste</b> (hoặc Ctrl+V)</li>
                        <li>Nhấn <b>⚡ PROCESS ALL</b></li>
                        <li>Chọn vị trí lưu → <b>🚀 CONVERT TO WORD</b></li>
                    </ol>
                </div>
            </div>

            <div class="section">
                <h2>⚙️ CÀI ĐẶT</h2>

                <h3>🔄 Auto Options (Tự động)</h3>
                <ul>
                    <li><b>Auto clean</b>: Tự động xóa ký tự thừa khi paste</li>
                    <li><b>Auto fix MathType</b>: Tự động sửa ký hiệu toán</li>
                    <li><b>Auto fix tables</b>: Tự động sửa bảng</li>
                    <li><b>Preserve formatting</b>: Giữ nguyên định dạng khi xử lý</li>
                </ul>

                <h3>💾 Export Options (Xuất file)</h3>
                <ul>
                    <li><b>Preserve line breaks</b>: Giữ nguyên xuống dòng</li>
                    <li><b>Use template</b>: Dùng template đã tạo</li>
                    <li><b>Fix MathType</b>: Sửa công thức khi xuất</li>
                    <li><b>Fix tables</b>: Sửa bảng khi xuất</li>
                    <li><b>Use HTML</b>: Dùng HTML (giữ format tốt hơn) - <em>Khuyến nghị BẬT</em></li>
                </ul>
            </div>

            <div class="section">
                <h2>🎨 TẠO TEMPLATE</h2>
                <p>Chuyển sang tab <b>🎨 Template</b> để tùy chỉnh:</p>
                <ul>
                    <li><b>Presets</b>: Mẫu có sẵn (Times New Roman 14, Calibri...)</li>
                    <li><b>Custom</b>: Tùy chỉnh font, cỡ chữ, màu, khoảng cách dòng</li>
                    <li>Nhấn <b>🔨 Create Template</b> để áp dụng</li>
                </ul>

                <div class="warning">
                    <strong>⚠️ Lưu ý:</strong>
                    <ul>
                        <li>Template chỉ áp dụng cho văn bản mới</li>
                        <li>Font trong template sẽ ghi đè font từ HTML/Rich Text</li>
                        <li>Để giữ font gốc, tắt "Use template"</li>
                    </ul>
                </div>
            </div>

            <div class="section">
                <h2>📊 ĐỊNH DẠNG HỖ TRỢ</h2>
                <table>
                    <tr>
                        <th>Định dạng</th>
                        <th>Markdown</th>
                        <th>HTML</th>
                        <th>Kết quả Word</th>
                    </tr>
                    <tr>
                        <td><b>Bold</b></td>
                        <td><code>**text**</code></td>
                        <td><code>&lt;b&gt;text&lt;/b&gt;</code></td>
                        <td>✅ Đậm</td>
                    </tr>
                    <tr>
                        <td><i>Italic</i></td>
                        <td><code>*text*</code></td>
                        <td><code>&lt;i&gt;text&lt;/i&gt;</code></td>
                        <td>✅ Nghiêng</td>
                    </tr>
                    <tr>
                        <td><u>Underline</u></td>
                        <td>-</td>
                        <td><code>&lt;u&gt;text&lt;/u&gt;</code></td>
                        <td>✅ Gạch chân</td>
                    </tr>
                    <tr>
                        <td><s>Strikethrough</s></td>
                        <td><code>~~text~~</code></td>
                        <td><code>&lt;s&gt;text&lt;/s&gt;</code></td>
                        <td>✅ Gạch ngang</td>
                    </tr>
                    <tr>
                        <td>Heading 1</td>
                        <td><code># Title</code></td>
                        <td><code>&lt;h1&gt;Title&lt;/h1&gt;</code></td>
                        <td>✅ Tiêu đề 1</td>
                    </tr>
                </table>
            </div>

            <div class="section">
                <h2>📐 CÔNG THỨC TOÁN</h2>
                
                <h3>Inline Math (công thức trong dòng)</h3>
                <pre>Công thức: $E = mc^2$ trong văn bản</pre>
                
                <h3>Display Math (công thức riêng dòng)</h3>
                <pre>$$
\\int_{a}^{b} f(x) dx = F(b) - F(a)
$$</pre>

                <h3>Ma trận</h3>
                <pre>$$
\\begin{bmatrix}
a & b \\\\
c & d
\\end{bmatrix}
$$</pre>

                <div class="info">
                    <strong>💡 Mẹo:</strong> Dùng <b>🔢 Fix MathType</b> để tự động chuyển đổi 
                    các ký hiệu đặc biệt (×, ÷, ≤, α, β...) sang LaTeX.
                </div>
            </div>

            <div class="section">
                <h2>📊 BẢNG BIỂU</h2>
                <p>Hỗ trợ bảng Markdown:</p>
                <pre>| Cột 1 | Cột 2 | Cột 3 |
|-------|-------|-------|
| A     | B     | C     |
| 1     | 2     | 3     |</pre>

                <p>Dùng <b>📊 Fix Tables</b> để tự động sửa:</p>
                <ul>
                    <li>Thêm dòng phân cách (separator) nếu thiếu</li>
                    <li>Căn chỉnh số cột</li>
                    <li>Xử lý công thức toán trong bảng</li>
                </ul>
            </div>

            <div class="section">
                <h2>🐛 XỬ LÝ LỖI</h2>
                
                <h3>❌ Lỗi thường gặp:</h3>
                <table>
                    <tr>
                        <th>Lỗi</th>
                        <th>Nguyên nhân</th>
                        <th>Cách sửa</th>
                    </tr>
                    <tr>
                        <td>Clipboard empty</td>
                        <td>Clipboard trống</td>
                        <td>Copy lại văn bản</td>
                    </tr>
                    <tr>
                        <td>No text</td>
                        <td>Không có nội dung</td>
                        <td>Paste hoặc nhập văn bản</td>
                    </tr>
                    <tr>
                        <td>Template error</td>
                        <td>Template bị lỗi/thiếu</td>
                        <td>Tạo lại template</td>
                    </tr>
                    <tr>
                        <td>Pandoc error</td>
                        <td>Chưa cài Pandoc</td>
                        <td>Cài Pandoc từ pandoc.org</td>
                    </tr>
                </table>

                <div class="warning">
                    <strong>⚠️ Nếu gặp lỗi:</strong>
                    <ol>
                        <li>Kiểm tra Log Console (phía dưới)</li>
                        <li>Thử <b>Clear</b> và paste lại</li>
                        <li>Tắt các tùy chọn auto, thử từng bước</li>
                        <li>Kiểm tra Pandoc đã cài đặt chưa</li>
                    </ol>
                </div>
            </div>

            <div class="section">
                <h2>💡 MẸO & THỦ THUẬT</h2>
                <ul>
                    <li>🎯 <b>Giữ format tốt nhất</b>: Dùng "Paste Rich" + "Use HTML"</li>
                    <li>📝 <b>Văn bản đơn giản</b>: Dùng "Paste" thường là đủ</li>
                    <li>🔢 <b>Nhiều công thức</b>: Bật "Auto fix MathType"</li>
                    <li>📊 <b>Nhiều bảng</b>: Bật "Auto fix tables"</li>
                    <li>⚡ <b>Xử lý nhanh</b>: Dùng "PROCESS ALL" thay vì từng nút</li>
                    <li>👁️ <b>Kiểm tra trước</b>: Xem Preview để đảm bảo đúng format</li>
                    <li>💾 <b>Lưu template</b>: Tạo template riêng cho từng mục đích</li>
                </ul>
            </div>

            <div class="section">
                <h2>📞 HỖ TRỢ</h2>
                <p><strong>Version:</strong> 6.0 - Rich Text Support</p>
                <p><strong>Yêu cầu:</strong></p>
                <ul>
                    <li>Python 3.8+</li>
                    <li>Pandoc (pandoc.org)</li>
                    <li>PyQt6, pypandoc, python-docx, markdown</li>
                </ul>
                <p><strong>Phím tắt:</strong> Nhấn <span class="shortcut">F1</span> bất kỳ lúc nào để xem hướng dẫn này.</p>
            </div>

            <div style="text-align: center; margin-top: 30px; padding: 20px; background: #34495e; color: white; border-radius: 10px;">
                <h3>🌟 Chúc bạn sử dụng hiệu quả! 🌟</h3>
                <p>Nhấn <b>ESC</b> hoặc nút <b>Đóng</b> để thoát</p>
            </div>
        </body>
        </html>
        """
    },
    'en': {
        'title': '📖 User Guide - AI to Word v6.0',
        'content': """
        <html>
        <head>
            <style>
                body { 
                    font-family: 'Segoe UI', 'Arial', sans-serif; 
                    padding: 30px; 
                    line-height: 1.8;
                    background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
                }
                h1 { 
                    color: #2c3e50; 
                    border-bottom: 3px solid #3498db; 
                    padding-bottom: 10px;
                    text-align: center;
                }
                h2 { 
                    color: #2980b9; 
                    margin-top: 25px;
                    background: #ecf0f1;
                    padding: 10px;
                    border-radius: 5px;
                }
                h3 { 
                    color: #27ae60; 
                    margin-top: 15px;
                }
                .section {
                    background: white;
                    padding: 20px;
                    margin: 15px 0;
                    border-radius: 10px;
                    box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                }
                .highlight { 
                    background: #d4edda; 
                    border-left: 4px solid #28a745; 
                    padding: 15px; 
                    margin: 15px 0;
                    border-radius: 5px;
                }
                .warning { 
                    background: #fff3cd; 
                    border-left: 4px solid #ffc107; 
                    padding: 15px; 
                    margin: 15px 0;
                    border-radius: 5px;
                }
                .info {
                    background: #d1ecf1;
                    border-left: 4px solid #17a2b8;
                    padding: 15px;
                    margin: 15px 0;
                    border-radius: 5px;
                }
                table { 
                    border-collapse: collapse; 
                    width: 100%; 
                    margin: 20px 0;
                    background: white;
                }
                th { 
                    background: #3498db; 
                    color: white; 
                    padding: 12px;
                    font-weight: bold;
                }
                td { 
                    border: 1px solid #ddd; 
                    padding: 12px;
                }
                tr:nth-child(even) { background: #f8f9fa; }
                tr:hover { background: #e9ecef; }
                code {
                    background: #f4f4f4;
                    padding: 3px 8px;
                    border-radius: 3px;
                    font-family: 'Cascadia Code', 'Consolas', monospace;
                    color: #e83e8c;
                }
                pre {
                    background: #2c3e50;
                    color: #ecf0f1;
                    padding: 15px;
                    border-radius: 5px;
                    overflow-x: auto;
                }
                .shortcut {
                    display: inline-block;
                    background: #6c757d;
                    color: white;
                    padding: 3px 8px;
                    border-radius: 3px;
                    font-family: monospace;
                    margin: 0 3px;
                }
                ul, ol {
                    margin: 10px 0;
                    padding-left: 30px;
                }
                li {
                    margin: 8px 0;
                }
            </style>
        </head>
        <body>
            <h1>📖 USER GUIDE</h1>
            <p style="text-align: center; font-size: 1.1em; color: #7f8c8d;">
                AI to Word Converter v6.0 - Rich Text Formatting Support
            </p>

            <div class="section">
                <h2>🎯 OVERVIEW</h2>
                <p>Convert AI-generated text (ChatGPT, Claude...) to Word (.docx) files 
                with rich text formatting preservation (bold, italic, fonts...).</p>
                
                <div class="highlight">
                    <strong>🆕 NEW FEATURES v6.0:</strong>
                    <ul>
                        <li>✅ <b>Preserve Formatting</b>: Bold, Italic, Underline, Font</li>
                        <li>✅ <b>Rich Text Paste</b>: Paste from Word/Web with formatting</li>
                        <li>✅ <b>Auto Detection</b>: Recognize formatting from clipboard</li>
                        <li>✅ <b>HTML Support</b>: Convert with HTML for better formatting</li>
                    </ul>
                </div>
            </div>

            <div class="section">
                <h2>⌨️ KEYBOARD SHORTCUTS</h2>
                <table>
                    <tr>
                        <th>Key</th>
                        <th>Function</th>
                    </tr>
                    <tr>
                        <td><span class="shortcut">F1</span></td>
                        <td>Show this help guide</td>
                    </tr>
                    <tr>
                        <td><span class="shortcut">Ctrl+V</span></td>
                        <td>Paste plain text (no formatting)</td>
                    </tr>
                    <tr>
                        <td><span class="shortcut">Ctrl+Shift+V</span></td>
                        <td>Paste with formatting (Rich Text)</td>
                    </tr>
                    <tr>
                        <td><span class="shortcut">Ctrl+S</span></td>
                        <td>Save to Word (need to set path first)</td>
                    </tr>
                </table>
            </div>

            <div class="section">
                <h2>🛠️ TOOLS</h2>
                
                <h3>📋 Paste Buttons</h3>
                <table>
                    <tr>
                        <th>Button</th>
                        <th>Description</th>
                        <th>When to Use</th>
                    </tr>
                    <tr>
                        <td><b>📋 Paste</b></td>
                        <td>Paste plain text only</td>
                        <td>Text without special formatting</td>
                    </tr>
                    <tr>
                        <td><b>📋+ Paste Rich</b></td>
                        <td>Paste with formatting (bold, italic, font)</td>
                        <td>Copy from Word, Web with formatting</td>
                    </tr>
                </table>

                <h3>🔧 Processing Buttons</h3>
                <ul>
                    <li><b>🧹 Clean AI</b>: Remove AI artifacts (```markdown, ``` ...)</li>
                    <li><b>📐 Fix LaTeX</b>: Normalize LaTeX math formulas</li>
                    <li><b>🔢 Fix MathType</b>: Convert MathType symbols → LaTeX</li>
                    <li><b>📊 Fix Tables</b>: Fix Markdown table formatting</li>
                    <li><b>⚡ PROCESS ALL</b>: Apply all processing at once</li>
                </ul>

                <h3>🗑️ Other Buttons</h3>
                <ul>
                    <li><b>Clear</b>: Clear all content</li>
                    <li><b>🔄</b>: Refresh preview</li>
                </ul>
            </div>

            <div class="section">
                <h2>✅ WORKFLOW</h2>
                
                <div class="info">
                    <h3>📝 Method 1: Rich Text Paste (Recommended)</h3>
                    <ol>
                        <li>Copy formatted text from Word/Web/AI</li>
                        <li>Click <b>📋+ Paste Rich</b></li>
                        <li>Check "Style info" to see detected formatting</li>
                        <li>Click <b>⚡ PROCESS ALL</b></li>
                        <li>Select save location → <b>🚀 CONVERT TO WORD</b></li>
                    </ol>
                </div>

                <div class="info">
                    <h3>📄 Method 2: Plain Paste</h3>
                    <ol>
                        <li>Copy text from AI</li>
                        <li>Click <b>📋 Paste</b> (or Ctrl+V)</li>
                        <li>Click <b>⚡ PROCESS ALL</b></li>
                        <li>Select save location → <b>🚀 CONVERT TO WORD</b></li>
                    </ol>
                </div>
            </div>

            <div class="section">
                <h2>⚙️ SETTINGS</h2>

                <h3>🔄 Auto Options</h3>
                <ul>
                    <li><b>Auto clean</b>: Auto remove artifacts when pasting</li>
                    <li><b>Auto fix MathType</b>: Auto fix math symbols</li>
                    <li><b>Auto fix tables</b>: Auto fix tables</li>
                    <li><b>Preserve formatting</b>: Keep formatting during processing</li>
                </ul>

                <h3>💾 Export Options</h3>
                <ul>
                    <li><b>Preserve line breaks</b>: Keep line breaks</li>
                    <li><b>Use template</b>: Use created template</li>
                    <li><b>Fix MathType</b>: Fix formulas when exporting</li>
                    <li><b>Fix tables</b>: Fix tables when exporting</li>
                    <li><b>Use HTML</b>: Use HTML (better formatting) - <em>Recommended ON</em></li>
                </ul>
            </div>

            <div class="section">
                <h2>🎨 CREATE TEMPLATE</h2>
                <p>Go to <b>🎨 Template</b> tab to customize:</p>
                <ul>
                    <li><b>Presets</b>: Built-in templates (Times New Roman 14, Calibri...)</li>
                    <li><b>Custom</b>: Customize font, size, color, line spacing</li>
                    <li>Click <b>🔨 Create Template</b> to apply</li>
                </ul>

                <div class="warning">
                    <strong>⚠️ Note:</strong>
                    <ul>
                        <li>Template applies to new documents only</li>
                        <li>Template font overrides HTML/Rich Text fonts</li>
                        <li>To keep original font, disable "Use template"</li>
                    </ul>
                </div>
            </div>

            <div class="section">
                <h2>📊 SUPPORTED FORMATTING</h2>
                <table>
                    <tr>
                        <th>Format</th>
                        <th>Markdown</th>
                        <th>HTML</th>
                        <th>Word Result</th>
                    </tr>
                    <tr>
                        <td><b>Bold</b></td>
                        <td><code>**text**</code></td>
                        <td><code>&lt;b&gt;text&lt;/b&gt;</code></td>
                        <td>✅ Bold</td>
                    </tr>
                    <tr>
                        <td><i>Italic</i></td>
                        <td><code>*text*</code></td>
                        <td><code>&lt;i&gt;text&lt;/i&gt;</code></td>
                        <td>✅ Italic</td>
                    </tr>
                    <tr>
                        <td><u>Underline</u></td>
                        <td>-</td>
                        <td><code>&lt;u&gt;text&lt;/u&gt;</code></td>
                        <td>✅ Underline</td>
                    </tr>
                    <tr>
                        <td><s>Strikethrough</s></td>
                        <td><code>~~text~~</code></td>
                        <td><code>&lt;s&gt;text&lt;/s&gt;</code></td>
                        <td>✅ Strikethrough</td>
                    </tr>
                    <tr>
                        <td>Heading 1</td>
                        <td><code># Title</code></td>
                        <td><code>&lt;h1&gt;Title&lt;/h1&gt;</code></td>
                        <td>✅ Heading 1</td>
                    </tr>
                </table>
            </div>

            <div class="section">
                <h2>📐 MATH FORMULAS</h2>
                
                <h3>Inline Math</h3>
                <pre>Formula: $E = mc^2$ in text</pre>
                
                <h3>Display Math</h3>
                <pre>$$
\\int_{a}^{b} f(x) dx = F(b) - F(a)
$$</pre>

                <h3>Matrix</h3>
                <pre>$$
\\begin{bmatrix}
a & b \\\\
c & d
\\end{bmatrix}
$$</pre>

                <div class="info">
                    <strong>💡 Tip:</strong> Use <b>🔢 Fix MathType</b> to auto-convert 
                    special symbols (×, ÷, ≤, α, β...) to LaTeX.
                </div>
            </div>

            <div class="section">
                <h2>📊 TABLES</h2>
                <p>Supports Markdown tables:</p>
                <pre>| Column 1 | Column 2 | Column 3 |
|----------|----------|----------|
| A        | B        | C        |
| 1        | 2        | 3        |</pre>

                <p>Use <b>📊 Fix Tables</b> to auto-fix:</p>
                <ul>
                    <li>Add separator line if missing</li>
                    <li>Align column count</li>
                    <li>Handle math formulas in tables</li>
                </ul>
            </div>

            <div class="section">
                <h2>🐛 TROUBLESHOOTING</h2>
                
                <h3>❌ Common Errors:</h3>
                <table>
                    <tr>
                        <th>Error</th>
                        <th>Cause</th>
                        <th>Solution</th>
                    </tr>
                    <tr>
                        <td>Clipboard empty</td>
                        <td>Clipboard is empty</td>
                        <td>Copy text again</td>
                    </tr>
                    <tr>
                        <td>No text</td>
                        <td>No content</td>
                        <td>Paste or enter text</td>
                    </tr>
                    <tr>
                        <td>Template error</td>
                        <td>Template corrupted/missing</td>
                        <td>Recreate template</td>
                    </tr>
                    <tr>
                        <td>Pandoc error</td>
                        <td>Pandoc not installed</td>
                        <td>Install Pandoc from pandoc.org</td>
                    </tr>
                </table>

                <div class="warning">
                    <strong>⚠️ If you encounter errors:</strong>
                    <ol>
                        <li>Check Log Console (bottom)</li>
                        <li>Try <b>Clear</b> and paste again</li>
                        <li>Disable auto options, try step by step</li>
                        <li>Check if Pandoc is installed</li>
                    </ol>
                </div>
            </div>

            <div class="section">
                <h2>💡 TIPS & TRICKS</h2>
                <ul>
                    <li>🎯 <b>Best formatting</b>: Use "Paste Rich" + "Use HTML"</li>
                    <li>📝 <b>Simple text</b>: Regular "Paste" is enough</li>
                    <li>🔢 <b>Many formulas</b>: Enable "Auto fix MathType"</li>
                    <li>📊 <b>Many tables</b>: Enable "Auto fix tables"</li>
                    <li>⚡ <b>Quick processing</b>: Use "PROCESS ALL" instead of individual buttons</li>
                    <li>👁️ <b>Check before export</b>: Use Preview to verify formatting</li>
                    <li>💾 <b>Save templates</b>: Create different templates for different purposes</li>
                </ul>
            </div>

            <div class="section">
                <h2>📞 SUPPORT</h2>
                <p><strong>Version:</strong> 6.0 - Rich Text Support</p>
                <p><strong>Requirements:</strong></p>
                <ul>
                    <li>Python 3.8+</li>
                    <li>Pandoc (pandoc.org)</li>
                    <li>PyQt6, pypandoc, python-docx, markdown</li>
                </ul>
                <p><strong>Shortcuts:</strong> Press <span class="shortcut">F1</span> anytime to view this guide.</p>
            </div>

            <div style="text-align: center; margin-top: 30px; padding: 20px; background: #34495e; color: white; border-radius: 10px;">
                <h3>🌟 Happy Converting! 🌟</h3>
                <p>Press <b>ESC</b> or <b>Close</b> button to exit</p>
            </div>
        </body>
        </html>
        """
    }
}


# ================================================================
#  HelpDialog - Bilingual Help Window
# ================================================================
class HelpDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("📖 Help - AI to Word v6.0")
        self.resize(900, 700)
        self.current_language = 'vi'  # Default Vietnamese
        self.initUI()
        
    def initUI(self):
        layout = QVBoxLayout(self)
        
        # Language selection
        lang_group = QHBoxLayout()
        lang_label = QLabel("🌐 Language / Ngôn ngữ:")
        lang_label.setStyleSheet("font-weight: bold;")
        
        self.radio_vi = QRadioButton("🇻🇳 Tiếng Việt")
        self.radio_en = QRadioButton("🇬🇧 English")
        self.radio_vi.setChecked(True)
        
        lang_button_group = QButtonGroup(self)
        lang_button_group.addButton(self.radio_vi)
        lang_button_group.addButton(self.radio_en)
        
        self.radio_vi.toggled.connect(self.on_language_changed)
        self.radio_en.toggled.connect(self.on_language_changed)
        
        lang_group.addWidget(lang_label)
        lang_group.addWidget(self.radio_vi)
        lang_group.addWidget(self.radio_en)
        lang_group.addStretch()
        
        layout.addLayout(lang_group)
        
        # Help content (WebEngine for rich HTML)
        self.help_view = QWebEngineView()
        self.help_view.setHtml(HELP_CONTENT['vi']['content'])
        layout.addWidget(self.help_view)
        
        # Buttons
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        button_box.rejected.connect(self.accept)
        layout.addWidget(button_box)
        
        # ESC to close
        self.setStyleSheet("""
            QDialog {
                background: #ecf0f1;
            }
            QRadioButton {
                font-size: 11pt;
                padding: 5px;
            }
            QRadioButton::indicator {
                width: 18px;
                height: 18px;
            }
        """)
    
    def on_language_changed(self):
        if self.radio_vi.isChecked():
            self.current_language = 'vi'
        else:
            self.current_language = 'en'
        
        # Update content
        content = HELP_CONTENT[self.current_language]['content']
        self.help_view.setHtml(content)
    
    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Escape:
            self.accept()
        else:
            super().keyPressEvent(event)


# ================================================================
#  ClipboardHandler - LẤY RICH TEXT TỪ CLIPBOARD
# ================================================================
class ClipboardHandler:
    """
    Xử lý clipboard để giữ formatting (bold, italic, font).
    
    Priority:
    1. HTML (giữ đầy đủ formatting)
    2. RTF (Rich Text Format)
    3. Plain text (fallback)
    """
    
    @staticmethod
    def get_clipboard_content():
        """
        Lấy nội dung từ clipboard với formatting.
        
        Returns:
            dict: {
                'html': str or None,
                'text': str,
                'has_formatting': bool
            }
        """
        clipboard = QApplication.clipboard()
        mime_data = clipboard.mimeData()
        
        result = {
            'html': None,
            'text': '',
            'rtf': None,
            'has_formatting': False
        }
        
        # Try HTML first (best formatting preservation)
        if mime_data.hasHtml():
            result['html'] = mime_data.html()
            result['has_formatting'] = True
        
        # Try plain text
        if mime_data.hasText():
            result['text'] = mime_data.text()
        
        # Check for RTF (Windows)
        if mime_data.hasFormat('text/rtf'):
            try:
                result['rtf'] = bytes(mime_data.data('text/rtf')).decode('utf-8', errors='ignore')
                result['has_formatting'] = True
            except:
                pass
        
        # Also check application/rtf
        if mime_data.hasFormat('application/rtf'):
            try:
                result['rtf'] = bytes(mime_data.data('application/rtf')).decode('utf-8', errors='ignore')
                result['has_formatting'] = True
            except:
                pass
        
        return result
    
    @staticmethod
    def html_to_markdown(html):
        """
        Convert HTML to Markdown while preserving formatting.
        """
        if not html:
            return ''
        
        # Clean up HTML
        text = html
        
        # Remove HTML/HEAD/BODY tags but keep content
        text = re.sub(r'<html[^>]*>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'</html>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'<head>.*?</head>', '', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<body[^>]*>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'</body>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'<meta[^>]*>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'<!--.*?-->', '', text, flags=re.DOTALL)
        
        # Convert formatting tags to Markdown
        # Bold: <b>, <strong>
        text = re.sub(r'<b[^>]*>(.*?)</b>', r'**\1**', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<strong[^>]*>(.*?)</strong>', r'**\1**', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Italic: <i>, <em>
        text = re.sub(r'<i[^>]*>(.*?)</i>', r'*\1*', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<em[^>]*>(.*?)</em>', r'*\1*', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Underline: <u> → keep as is (no standard Markdown)
        text = re.sub(r'<u[^>]*>(.*?)</u>', r'<u>\1</u>', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Strikethrough: <s>, <strike>, <del>
        text = re.sub(r'<s[^>]*>(.*?)</s>', r'~~\1~~', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<strike[^>]*>(.*?)</strike>', r'~~\1~~', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<del[^>]*>(.*?)</del>', r'~~\1~~', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Superscript/Subscript (keep HTML for Pandoc)
        # <sup>, <sub> are kept as-is
        
        # Headings
        text = re.sub(r'<h1[^>]*>(.*?)</h1>', r'\n# \1\n', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<h2[^>]*>(.*?)</h2>', r'\n## \1\n', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<h3[^>]*>(.*?)</h3>', r'\n### \1\n', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<h4[^>]*>(.*?)</h4>', r'\n#### \1\n', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Paragraphs
        text = re.sub(r'<p[^>]*>(.*?)</p>', r'\1\n\n', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Line breaks
        text = re.sub(r'<br\s*/?>', '\n', text, flags=re.IGNORECASE)
        
        # Lists
        text = re.sub(r'<li[^>]*>(.*?)</li>', r'• \1\n', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<ul[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'</ul>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<ol[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'</ol>', '\n', text, flags=re.IGNORECASE)
        
        # Tables - keep HTML for better handling
        # Don't convert tables, let them pass through
        
        # Links
        text = re.sub(r'<a[^>]*href=["\']([^"\']*)["\'][^>]*>(.*?)</a>', r'[\2](\1)', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Remove remaining tags (but keep content)
        text = re.sub(r'<span[^>]*>(.*?)</span>', r'\1', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<div[^>]*>(.*?)</div>', r'\1\n', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<font[^>]*>(.*?)</font>', r'\1', text, flags=re.IGNORECASE | re.DOTALL)
        
        # Clean up
        text = re.sub(r'&nbsp;', ' ', text)
        text = re.sub(r'&amp;', '&', text)
        text = re.sub(r'&lt;', '<', text)
        text = re.sub(r'&gt;', '>', text)
        text = re.sub(r'&quot;', '"', text)
        text = re.sub(r'&#39;', "'", text)
        
        # Remove excessive whitespace
        text = re.sub(r'\n{3,}', '\n\n', text)
        text = re.sub(r' +', ' ', text)
        
        return text.strip()
    
    @staticmethod
    def extract_styles_from_html(html):
        """
        Trích xuất thông tin style từ HTML.
        
        Returns:
            dict: {
                'fonts': set of font names,
                'has_bold': bool,
                'has_italic': bool,
                'colors': set of colors
            }
        """
        styles = {
            'fonts': set(),
            'has_bold': False,
            'has_italic': False,
            'colors': set()
        }
        
        if not html:
            return styles
        
        # Check for bold
        if re.search(r'<b[^>]*>|<strong[^>]*>|font-weight:\s*bold', html, re.IGNORECASE):
            styles['has_bold'] = True
        
        # Check for italic
        if re.search(r'<i[^>]*>|<em[^>]*>|font-style:\s*italic', html, re.IGNORECASE):
            styles['has_italic'] = True
        
        # Extract fonts
        font_matches = re.findall(r'font-family:\s*["\']?([^"\';\}]+)', html, re.IGNORECASE)
        for font in font_matches:
            styles['fonts'].add(font.strip().split(',')[0].strip('"\''))
        
        # Extract colors
        color_matches = re.findall(r'color:\s*([^;\}]+)', html, re.IGNORECASE)
        for color in color_matches:
            styles['colors'].add(color.strip())
        
        return styles


# [Keep all existing classes: BalancedParser, LaTeXEnvironmentFixer, 
#  MathTypeConverter, TableProcessor, TextCleaner, TemplateManager as-is]

# ================================================================
#  BalancedParser
# ================================================================
class BalancedParser:
    @staticmethod
    def find_balanced(text, start, open_char='(', close_char=')'):
        if start >= len(text) or text[start] != open_char:
            return None, -1
        
        depth = 0
        i = start
        while i < len(text):
            if text[i] == open_char:
                depth += 1
            elif text[i] == close_char:
                depth -= 1
                if depth == 0:
                    return text[start + 1:i], i
            i += 1
        return None, -1


# ================================================================
#  LaTeXEnvironmentFixer
# ================================================================
class LaTeXEnvironmentFixer:
    ENVIRONMENTS = [
        'cases', 'matrix', 'pmatrix', 'bmatrix', 'Bmatrix',
        'vmatrix', 'Vmatrix', 'array', 'align', 'align*',
        'gather', 'gather*', 'equation', 'equation*', 'split'
    ]
    
    @staticmethod
    def fix_all(text):
        for env in LaTeXEnvironmentFixer.ENVIRONMENTS:
            text = LaTeXEnvironmentFixer._fix_environment(text, env)
        return text
    
    @staticmethod
    def _fix_environment(text, env_name):
        env_escaped = env_name.replace('*', r'\*')
        pattern = rf'(\\begin\{{{env_escaped}\}})(.*?)(\\end\{{{env_escaped}\}})'
        
        def process_match(match):
            begin_tag = match.group(1)
            content = match.group(2)
            end_tag = match.group(3)
            
            lines = content.split('\n')
            processed_lines = []
            content_lines = []
            
            for line in lines:
                stripped = line.strip()
                if stripped and not stripped.startswith('\\begin') and not stripped.startswith('\\end'):
                    content_lines.append(stripped)
            
            for i, stripped in enumerate(content_lines):
                is_last_line = (i == len(content_lines) - 1)
                
                if not is_last_line:
                    while stripped.endswith('\\'):
                        stripped = stripped[:-1].rstrip()
                    stripped = stripped + ' \\\\'
                
                processed_lines.append(stripped)
            
            new_content = '\n'.join(processed_lines)
            return f'{begin_tag}\n{new_content}\n{end_tag}'
        
        return re.sub(pattern, process_match, text, flags=re.DOTALL)


# ================================================================
#  MathTypeConverter
# ================================================================
class MathTypeConverter:
    _MATH_UNICODE_MAP = {
        '×': '\\times', '÷': '\\div', '±': '\\pm', '∓': '\\mp',
        '≤': '\\leq', '≥': '\\geq', '≠': '\\neq', '≈': '\\approx',
        '∞': '\\infty', '∑': '\\sum', '∏': '\\prod', '∫': '\\int',
        '∂': '\\partial', '∇': '\\nabla',
        'α': '\\alpha', 'β': '\\beta', 'γ': '\\gamma', 'δ': '\\delta',
        'ε': '\\epsilon', 'θ': '\\theta', 'λ': '\\lambda', 'μ': '\\mu',
        'π': '\\pi', 'σ': '\\sigma', 'φ': '\\phi', 'ω': '\\omega',
        'Δ': '\\Delta', 'Σ': '\\Sigma', 'Ω': '\\Omega',
        '→': '\\rightarrow', '←': '\\leftarrow', '↔': '\\leftrightarrow',
        '⇒': '\\Rightarrow', '⇐': '\\Leftarrow', '⇔': '\\Leftrightarrow',
    }

    @staticmethod
    def convert_all(text):
        text = MathTypeConverter._convert_cases(text)
        text = MathTypeConverter._convert_bmatrix(text)
        text = MathTypeConverter._convert_pmatrix(text)
        text = MathTypeConverter._convert_vmatrix(text)
        text = MathTypeConverter._convert_matrix(text)
        text = MathTypeConverter._convert_remaining_at_symbols(text)
        text = MathTypeConverter._convert_structural_symbols(text)
        text = MathTypeConverter._convert_math_unicode(text)
        text = MathTypeConverter._fix_sqrt(text)
        return text

    @staticmethod
    def _format_matrix_content(content):
        lines = content.split('@')
        processed_lines = []
        for line in lines:
            line = re.sub(r'\s*&\s*', ' & ', line)
            line = line.strip()
            if line:
                processed_lines.append(line)
        return ' \\\\\n'.join(processed_lines)

    @staticmethod
    def _convert_cases(text):
        result = []
        i = 0
        while i < len(text):
            if (i + 2 < len(text) and text[i] in '{├' and 
                text[i + 1] == '■' and text[i + 2] == '('):
                content, end_pos = BalancedParser.find_balanced(text, i + 2)
                if content is not None:
                    close = end_pos + 1
                    if close < len(text) and text[close] in '┤}':
                        close += 1
                    formatted = MathTypeConverter._format_matrix_content(content)
                    result.append(f'\\begin{{cases}}\n{formatted}\n\\end{{cases}}')
                    i = close
                    continue
            result.append(text[i])
            i += 1
        return ''.join(result)

    @staticmethod
    def _convert_bmatrix(text):
        return MathTypeConverter._convert_matrix_type(text, '[', ']', 'bmatrix')

    @staticmethod
    def _convert_pmatrix(text):
        return MathTypeConverter._convert_matrix_type(text, '(', ')', 'pmatrix')

    @staticmethod
    def _convert_vmatrix(text):
        result = []
        i = 0
        while i < len(text):
            if (i + 2 < len(text) and text[i] == '|' and 
                text[i + 1] == '■' and text[i + 2] == '('):
                content, end_pos = BalancedParser.find_balanced(text, i + 2)
                if content is not None:
                    close = end_pos + 1
                    if close < len(text) and text[close] == '|':
                        close += 1
                    formatted = MathTypeConverter._format_matrix_content(content)
                    result.append(f'\\begin{{vmatrix}}\n{formatted}\n\\end{{vmatrix}}')
                    i = close
                    continue
            result.append(text[i])
            i += 1
        return ''.join(result)

    @staticmethod
    def _convert_matrix_type(text, open_bracket, close_bracket, env_name):
        result = []
        i = 0
        while i < len(text):
            if (i + 2 < len(text) and text[i] == open_bracket and 
                text[i + 1] == '■' and text[i + 2] == '('):
                content, end_pos = BalancedParser.find_balanced(text, i + 2)
                if content is not None:
                    close = end_pos + 1
                    if close < len(text) and text[close] == close_bracket:
                        close += 1
                    formatted = MathTypeConverter._format_matrix_content(content)
                    result.append(f'\\begin{{{env_name}}}\n{formatted}\n\\end{{{env_name}}}')
                    i = close
                    continue
            result.append(text[i])
            i += 1
        return ''.join(result)

    @staticmethod
    def _convert_matrix(text):
        result = []
        i = 0
        while i < len(text):
            if i + 1 < len(text) and text[i] == '■' and text[i + 1] == '(':
                content, end_pos = BalancedParser.find_balanced(text, i + 1)
                if content is not None:
                    formatted = MathTypeConverter._format_matrix_content(content)
                    result.append(f'\\begin{{matrix}}\n{formatted}\n\\end{{matrix}}')
                    i = end_pos + 1
                    continue
            result.append(text[i])
            i += 1
        return ''.join(result)

    @staticmethod
    def _convert_remaining_at_symbols(text):
        def _fix_display(m):
            c = m.group(1)
            if '@' in c:
                c = c.replace('@', ' \\\\\n')
            return f'$${c}$$'
        return re.sub(r'\$\$(.*?)\$\$', _fix_display, text, flags=re.DOTALL)

    @staticmethod
    def _convert_structural_symbols(text):
        replacements = {'┤': '', '├': '', '┬': '', '┴': '', '│': '|'}
        for old, new in replacements.items():
            text = text.replace(old, new)
        return text

    @staticmethod
    def _convert_math_unicode(text):
        def _replace_in_math(match):
            content = match.group(0)
            for old, new in MathTypeConverter._MATH_UNICODE_MAP.items():
                content = content.replace(old, new)
            return content
        text = re.sub(r'\$\$.+?\$\$', _replace_in_math, text, flags=re.DOTALL)
        text = re.sub(r'(?<!\$)\$(?!\$).+?(?<!\$)\$(?!\$)', _replace_in_math, text)
        return text

    @staticmethod
    def _fix_sqrt(text):
        text = re.sub(r'√\(([^)]+)\)', r'\\sqrt{\1}', text)
        text = re.sub(r'√(\w+)', r'\\sqrt{\1}', text)
        return text


# ================================================================
#  TableProcessor
# ================================================================
class TableProcessor:
    @staticmethod
    def fix_tables(text):
        lines = text.split('\n')
        result = []
        i = 0
        
        while i < len(lines):
            line = lines[i]
            if '|' in line and TableProcessor._is_table_row(line):
                table_lines = [line]
                j = i + 1
                
                while j < len(lines) and '|' in lines[j] and TableProcessor._is_table_row(lines[j]):
                    table_lines.append(lines[j])
                    j += 1
                
                if len(table_lines) >= 2:
                    result.extend(TableProcessor._fix_table(table_lines))
                    i = j
                    continue
            
            result.append(line)
            i += 1
        
        return '\n'.join(result)

    @staticmethod
    def _is_table_row(line):
        stripped = line.strip()
        return bool(stripped) and (stripped.startswith('|') or stripped.endswith('|'))

    @staticmethod
    def _is_separator(line):
        content = re.sub(r'[\|\s]', '', line.strip())
        return bool(content) and all(c in '-:' for c in content)

    @staticmethod
    def _split_row(line):
        stripped = line.strip()
        if stripped.startswith('|'):
            stripped = stripped[1:]
        if stripped.endswith('|'):
            stripped = stripped[:-1]

        cells = []
        buffer = ''
        in_math = False
        
        for char in stripped:
            if char == '$':
                in_math = not in_math
                buffer += char
            elif char == '|' and not in_math:
                cells.append(buffer.strip())
                buffer = ''
            else:
                buffer += char
        
        cells.append(buffer.strip())
        return cells

    @staticmethod
    def _fix_table(lines):
        normalized = []
        for line in lines:
            stripped = line.strip()
            if not stripped.startswith('|'):
                stripped = '| ' + stripped
            if not stripped.endswith('|'):
                stripped = stripped + ' |'
            normalized.append(stripped)

        num_cols = len(TableProcessor._split_row(normalized[0]))
        has_separator = (len(normalized) > 1 and TableProcessor._is_separator(normalized[1]))

        output = [normalized[0]]
        if not has_separator:
            output.append('|' + '|'.join([' --- ' for _ in range(num_cols)]) + '|')
            output.extend(normalized[1:])
        else:
            output.extend(normalized[1:])

        return [''] + output + ['']


# ================================================================
#  TextCleaner
# ================================================================
class TextCleaner:
    @staticmethod
    def remove_ai_artifacts(text):
        patterns = [
            r'^```(?:markdown|md|latex|text|plaintext|html|python|json)?\s*\n',
            r'\n```\s*$',
            r'^```\w*\s*',
            r'```\s*$',
        ]
        for pattern in patterns:
            text = re.sub(pattern, '', text, flags=re.MULTILINE)
        return text.strip()

    @staticmethod
    def normalize_latex(text):
        text = re.sub(r'\\\[\s*', '\n$$\n', text)
        text = re.sub(r'\s*\\\]', '\n$$\n', text)
        text = re.sub(r'\\\(\s*', '$', text)
        text = re.sub(r'\s*\\\)', '$', text)
        text = re.sub(
            r'\\begin\{equation\*?\}(.*?)\\end\{equation\*?\}',
            r'\n$$\1$$\n', text, flags=re.DOTALL
        )
        text = re.sub(r'\$\$\$\$', '$$\n$$', text)
        text = re.sub(r'([^\n])\$\$', r'\1\n$$', text)
        text = re.sub(r'\$\$([^\n$])', r'$$\n\1', text)
        return text

    @staticmethod
    def preserve_line_breaks(text):
        lines = text.split('\n')
        result = []
        in_code = False
        in_math = False

        for i, line in enumerate(lines):
            stripped = line.strip()

            if stripped.startswith('```'):
                in_code = not in_code

            if stripped == '$$':
                in_math = not in_math

            if in_code or in_math:
                result.append(line)
                continue

            is_special = (
                not stripped or
                stripped.startswith('#') or
                stripped.startswith('$$') or
                stripped.startswith('|') or
                stripped.startswith('\\begin') or
                stripped.startswith('\\end') or
                re.match(r'^[\s]*[-*+]\s', line) or
                re.match(r'^[\s]*\d+\.\s', line)
            )

            if not is_special and i < len(lines) - 1:
                next_line = lines[i + 1].strip()
                next_special = (
                    not next_line or
                    next_line.startswith('#') or
                    next_line.startswith('$$') or
                    next_line.startswith('|') or
                    next_line.startswith('\\begin') or
                    next_line.startswith('\\end')
                )
                
                if not next_special and not line.rstrip().endswith('  '):
                    line = line.rstrip() + '  '

            result.append(line)

        return '\n'.join(result)

    @staticmethod
    def full_cleanup(text, preserve_formatting=True):
        """
        Full cleanup với option giữ formatting.
        """
        text = TextCleaner.remove_ai_artifacts(text)
        text = TextCleaner.normalize_latex(text)
        text = MathTypeConverter.convert_all(text)
        text = LaTeXEnvironmentFixer.fix_all(text)
        text = TableProcessor.fix_tables(text)
        text = re.sub(r'\n{3,}', '\n\n', text)
        text = TextCleaner.preserve_line_breaks(text)
        return text


# ================================================================
#  TemplateManager
# ================================================================
class TemplateManager:
    PRESETS = {
        "Việt Nam - Times New Roman 14": {
            "body_font": "Times New Roman",
            "body_size": 14,
            "heading_font": "Times New Roman",
            "heading_color": "000000",
            "line_spacing": 1.5,
        },
        "Mặc định - Times New Roman 13": {
            "body_font": "Times New Roman",
            "body_size": 13,
            "heading_font": "Times New Roman",
            "heading_color": "000000",
            "line_spacing": 1.5,
        },
        "Hiện đại - Calibri": {
            "body_font": "Calibri",
            "body_size": 11,
            "heading_font": "Calibri Light",
            "heading_color": "2F5496",
            "line_spacing": 1.15,
        },
    }

    @staticmethod
    def get_default_path():
        if getattr(sys, 'frozen', False):
            base_path = sys._MEIPASS
        else:
            try:
                base_path = Path(__file__).parent
            except NameError:
                base_path = Path.cwd()
        return str(Path(base_path) / "template.docx")

    @staticmethod
    def create_template(path, settings):
        doc = Document()

        normal_style = doc.styles['Normal']
        normal_style.font.name = settings.get('body_font', 'Times New Roman')
        normal_style.font.size = Pt(settings.get('body_size', 14))
        normal_style.element.rPr.rFonts.set(qn('w:eastAsia'), settings.get('body_font'))

        para_format = normal_style.paragraph_format
        line_spacing = settings.get('line_spacing', 1.5)
        
        if line_spacing == 1.0:
            para_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        elif line_spacing == 1.5:
            para_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        elif line_spacing == 2.0:
            para_format.line_spacing_rule = WD_LINE_SPACING.DOUBLE
        else:
            para_format.line_spacing = line_spacing
        
        para_format.space_after = Pt(6)

        heading_color = settings.get('heading_color', '000000')
        heading_sizes = {'Heading 1': 16, 'Heading 2': 14, 'Heading 3': 13}
        
        for heading_name, font_size in heading_sizes.items():
            try:
                heading_style = doc.styles[heading_name]
                heading_style.font.name = settings.get('heading_font')
                heading_style.font.size = Pt(font_size)
                heading_style.font.bold = True
                heading_style.font.color.rgb = RGBColor(
                    int(heading_color[0:2], 16),
                    int(heading_color[2:4], 16),
                    int(heading_color[4:6], 16)
                )
            except Exception:
                pass

        for section in doc.sections:
            section.top_margin = Inches(1)
            section.bottom_margin = Inches(1)
            section.left_margin = Inches(1.25)
            section.right_margin = Inches(1)

        doc.add_heading('Sample', level=1)
        doc.add_paragraph('Sample text.')
        doc.save(path)
        return path


# ================================================================
#  GUI - Enhanced with F1 Help
# ================================================================
class MarkdownToWordApp(QWidget):
    def __init__(self):
        super().__init__()
        self.preview_timer = QTimer()
        self.preview_timer.setSingleShot(True)
        self.preview_timer.timeout.connect(self.do_update_preview)
        self.template_path = None
        self._content_processed = False
        self._clipboard_html = None
        self._detected_styles = None
        self.initUI()
        self._initialize_template()
        self._setup_shortcuts()

    def _setup_shortcuts(self):
        """Setup keyboard shortcuts"""
        # F1 - Help
        help_shortcut = QShortcut(QKeySequence(Qt.Key.Key_F1), self)
        help_shortcut.activated.connect(self.show_help)
        
        # Ctrl+S - Save
        save_shortcut = QShortcut(QKeySequence.StandardKey.Save, self)
        save_shortcut.activated.connect(self.convert_to_word)
        
        # Ctrl+Shift+V - Paste Rich
        paste_rich_shortcut = QShortcut(QKeySequence("Ctrl+Shift+V"), self)
        paste_rich_shortcut.activated.connect(self.paste_rich_text)

    def show_help(self):
        """Show help dialog (F1)"""
        help_dialog = HelpDialog(self)
        help_dialog.exec()

    def _initialize_template(self):
        try:
            path = TemplateManager.get_default_path()
            if not os.path.exists(path):
                TemplateManager.create_template(
                    path, TemplateManager.PRESETS["Việt Nam - Times New Roman 14"]
                )
                self.log_msg("📄 Template created")
            self.template_path = path
        except Exception as e:
            self.log_msg(f"⚠️ Template error: {e}")

    def initUI(self):
        self.setWindowTitle('🔄 AI to Word - Rich Text Support v6.0 (F1 for Help)')
        self.resize(1500, 950)
        self.setStyleSheet("""
            QWidget { font-family: 'Segoe UI', Arial; }
            QGroupBox {
                font-weight: bold; border: 2px solid #3498db;
                border-radius: 8px; margin-top: 12px; padding-top: 12px;
            }
            QGroupBox::title { subcontrol-origin: margin; left: 15px; color: #2980b9; }
            QTabBar::tab:selected { background: #3498db; color: white; }
        """)

        main_layout = QVBoxLayout()

        self.tabs = QTabWidget()
        
        editor_tab = QWidget()
        self._setup_editor_tab(editor_tab)
        self.tabs.addTab(editor_tab, "📝 Editor")

        template_tab = QWidget()
        self._setup_template_tab(template_tab)
        self.tabs.addTab(template_tab, "🎨 Template")

        help_tab = QWidget()
        self._setup_help_tab(help_tab)
        self.tabs.addTab(help_tab, "❓ Help (or press F1)")

        main_layout.addWidget(self.tabs)

        export_group = self._create_export_group()
        main_layout.addWidget(export_group)

        self.log_console = QTextEdit()
        self.log_console.setReadOnly(True)
        self.log_console.setMaximumHeight(100)
        self.log_console.setStyleSheet(
            "background: #1e1e1e; color: #4ec9b0; "
            "font-family: 'Cascadia Code', Consolas; padding: 8px;"
        )
        main_layout.addWidget(self.log_console)

        self.setLayout(main_layout)
        self.log_msg("✅ v6.0 ready - Press F1 for help")

    def _setup_editor_tab(self, parent):
        layout = QVBoxLayout(parent)

        # Main tools
        tools_group = QGroupBox("🛠️ Tools (Press F1 for help)")
        tools_layout = QHBoxLayout(tools_group)

        tool_buttons = [
            ("📋 Paste", self.paste_clipboard, None),
            ("📋+ Paste Rich", self.paste_rich_text, "background: #e67e22; color: white;"),
            ("🧹 Clean AI", self.clean_ai, None),
            ("📐 Fix LaTeX", self.normalize_latex_btn, None),
            ("🔢 Fix MathType", self.fix_mathtype, None),
            ("📊 Fix Tables", self.fix_tables, None),
            ("⚡ PROCESS ALL", self.full_process, "background: #9b59b6; color: white; font-weight: bold;"),
        ]

        for text, handler, style in tool_buttons:
            btn = QPushButton(text)
            btn.setMinimumHeight(36)
            if style:
                btn.setStyleSheet(style)
            btn.clicked.connect(handler)
            tools_layout.addWidget(btn)

        tools_layout.addStretch()
        
        # Help button
        help_btn = QPushButton("❓ F1")
        help_btn.setMinimumHeight(36)
        help_btn.setToolTip("Press F1 for detailed help")
        help_btn.setStyleSheet("background: #17a2b8; color: white;")
        help_btn.clicked.connect(self.show_help)
        tools_layout.addWidget(help_btn)
        
        clear_btn = QPushButton("🗑️ Clear")
        clear_btn.setMinimumHeight(36)
        clear_btn.clicked.connect(self.clear_all)
        tools_layout.addWidget(clear_btn)
        
        layout.addWidget(tools_group)

        # Auto options
        auto_layout = QHBoxLayout()
        self.chk_auto_clean = QCheckBox("🔄 Auto clean")
        self.chk_auto_clean.setChecked(True)
        self.chk_auto_mathtype = QCheckBox("🔄 Auto fix MathType")
        self.chk_auto_mathtype.setChecked(True)
        self.chk_auto_table = QCheckBox("🔄 Auto fix tables")
        self.chk_auto_table.setChecked(True)
        self.chk_preserve_formatting = QCheckBox("🎨 Preserve formatting")
        self.chk_preserve_formatting.setChecked(True)
        
        auto_layout.addWidget(self.chk_auto_clean)
        auto_layout.addWidget(self.chk_auto_mathtype)
        auto_layout.addWidget(self.chk_auto_table)
        auto_layout.addWidget(self.chk_preserve_formatting)
        auto_layout.addStretch()
        layout.addLayout(auto_layout)

        # Style info label
        self.style_info_label = QLabel("📊 Style info: No content")
        self.style_info_label.setStyleSheet("color: #666; padding: 5px;")
        layout.addWidget(self.style_info_label)

        # Editor and preview
        splitter = QSplitter(Qt.Orientation.Horizontal)

        editor_frame = QFrame()
        editor_layout = QVBoxLayout(editor_frame)
        editor_layout.addWidget(QLabel("📝 INPUT:"))
        
        self.text_editor = QTextEdit()
        self.text_editor.setFont(QFont("Cascadia Code", 11))
        self.text_editor.setAcceptRichText(True)
        self.text_editor.setPlaceholderText(
            "Paste content here...\n\n"
            "✅ NEW FEATURES:\n"
            "• 📋+ Paste Rich: Keeps bold, italic, fonts\n"
            "• Auto-detect formatting from Word/Web\n"
            "• Convert to Markdown with styles\n\n"
            "💡 Press F1 for detailed help!"
        )
        self.text_editor.textChanged.connect(self._on_text_changed)
        editor_layout.addWidget(self.text_editor)
        splitter.addWidget(editor_frame)

        preview_frame = QFrame()
        preview_layout = QVBoxLayout(preview_frame)
        
        preview_header = QHBoxLayout()
        preview_header.addWidget(QLabel("👁️ PREVIEW:"))
        preview_header.addStretch()
        
        refresh_btn = QPushButton("🔄")
        refresh_btn.setMaximumWidth(40)
        refresh_btn.clicked.connect(self.do_update_preview)
        preview_header.addWidget(refresh_btn)
        preview_layout.addLayout(preview_header)
        
        self.preview = QWebEngineView()
        self.preview.setHtml(self._get_empty_preview())
        preview_layout.addWidget(self.preview)
        splitter.addWidget(preview_frame)

        splitter.setSizes([550, 550])
        layout.addWidget(splitter, 1)

    def _create_export_group(self):
        export_group = QGroupBox("💾 Export (Ctrl+S to save)")
        export_layout = QVBoxLayout(export_group)

        path_layout = QHBoxLayout()
        self.input_save_path = QLineEdit()
        self.input_save_path.setReadOnly(True)
        self.input_save_path.setPlaceholderText("Select save location...")
        self.input_save_path.setMinimumHeight(38)
        
        browse_btn = QPushButton("📁 Browse")
        browse_btn.setMinimumHeight(38)
        browse_btn.clicked.connect(self.browse_save_path)
        
        path_layout.addWidget(QLabel("📂"))
        path_layout.addWidget(self.input_save_path, 1)
        path_layout.addWidget(browse_btn)
        export_layout.addLayout(path_layout)

        options_layout = QHBoxLayout()
        self.chk_preserve_breaks = QCheckBox("📄 Preserve line breaks")
        self.chk_preserve_breaks.setChecked(True)
        self.chk_use_template = QCheckBox("🎨 Use template")
        self.chk_use_template.setChecked(True)
        self.chk_fix_mathtype = QCheckBox("🔢 Fix MathType")
        self.chk_fix_mathtype.setChecked(True)
        self.chk_fix_tables = QCheckBox("📊 Fix tables")
        self.chk_fix_tables.setChecked(True)
        self.chk_use_html = QCheckBox("🌐 Use HTML (better formatting)")
        self.chk_use_html.setChecked(True)
        
        options_layout.addWidget(self.chk_preserve_breaks)
        options_layout.addWidget(self.chk_use_template)
        options_layout.addWidget(self.chk_fix_mathtype)
        options_layout.addWidget(self.chk_fix_tables)
        options_layout.addWidget(self.chk_use_html)
        options_layout.addStretch()
        export_layout.addLayout(options_layout)

        self.btn_convert = QPushButton("🚀 CONVERT TO WORD (Ctrl+S)")
        self.btn_convert.setFont(QFont("Arial", 14, QFont.Weight.Bold))
        self.btn_convert.setMinimumHeight(60)
        self.btn_convert.setStyleSheet("""
            QPushButton { background: #27ae60; color: white; border-radius: 10px; }
            QPushButton:hover { background: #219a52; }
        """)
        self.btn_convert.clicked.connect(self.convert_to_word)
        export_layout.addWidget(self.btn_convert)

        return export_group

    def _setup_template_tab(self, parent):
        layout = QVBoxLayout(parent)

        preset_group = QGroupBox("📚 Presets")
        preset_layout = QHBoxLayout(preset_group)
        
        self.combo_preset = QComboBox()
        self.combo_preset.addItems(list(TemplateManager.PRESETS.keys()))
        self.combo_preset.setMinimumHeight(35)
        self.combo_preset.currentTextChanged.connect(self._on_preset_change)
        
        apply_preset_btn = QPushButton("✅ Apply")
        apply_preset_btn.setMinimumHeight(35)
        apply_preset_btn.clicked.connect(self._apply_preset)
        
        preset_layout.addWidget(self.combo_preset, 1)
        preset_layout.addWidget(apply_preset_btn)
        layout.addWidget(preset_group)

        custom_group = QGroupBox("✏️ Custom")
        custom_layout = QFormLayout(custom_group)
        
        self.combo_font = QComboBox()
        self.combo_font.addItems(["Times New Roman", "Arial", "Calibri", "Tahoma"])
        custom_layout.addRow("Font:", self.combo_font)

        self.spin_size = QSpinBox()
        self.spin_size.setRange(8, 28)
        self.spin_size.setValue(14)
        self.spin_size.setSuffix(" pt")
        custom_layout.addRow("Size:", self.spin_size)

        color_layout = QHBoxLayout()
        self.txt_color = QLineEdit("#000000")
        self.txt_color.setMaximumWidth(80)
        
        color_picker_btn = QPushButton("🎨")
        color_picker_btn.clicked.connect(self._pick_color)
        
        self.color_preview = QLabel()
        self.color_preview.setFixedSize(30, 30)
        self.color_preview.setStyleSheet("background: #000; border: 1px solid #000;")
        
        color_layout.addWidget(self.txt_color)
        color_layout.addWidget(color_picker_btn)
        color_layout.addWidget(self.color_preview)
        color_layout.addStretch()
        custom_layout.addRow("Heading color:", color_layout)

        self.combo_spacing = QComboBox()
        self.combo_spacing.addItems(["1.0", "1.15", "1.5", "2.0"])
        self.combo_spacing.setCurrentText("1.5")
        custom_layout.addRow("Line spacing:", self.combo_spacing)

        layout.addWidget(custom_group)

        create_template_btn = QPushButton("🔨 Create Template")
        create_template_btn.setMinimumHeight(45)
        create_template_btn.setStyleSheet("background: #3498db; color: white; font-weight: bold;")
        create_template_btn.clicked.connect(self._create_custom_template)
        layout.addWidget(create_template_btn)
        
        layout.addStretch()

    def _setup_help_tab(self, parent):
        """Tab Help - shows brief help with F1 button"""
        layout = QVBoxLayout(parent)
        
        info_label = QLabel(
            "📖 <b>Press F1</b> for detailed bilingual help (Vietnamese/English)\n\n"
            "Or click the button below:"
        )
        info_label.setStyleSheet("font-size: 14pt; padding: 20px;")
        info_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(info_label)
        
        help_btn = QPushButton("📖 Open Full Help (F1)")
        help_btn.setMinimumHeight(60)
        help_btn.setStyleSheet("""
            QPushButton {
                background: #3498db;
                color: white;
                font-size: 16pt;
                font-weight: bold;
                border-radius: 10px;
            }
            QPushButton:hover {
                background: #2980b9;
            }
        """)
        help_btn.clicked.connect(self.show_help)
        layout.addWidget(help_btn, alignment=Qt.AlignmentFlag.AlignCenter)
        
        layout.addStretch()

    def _on_text_changed(self):
        self._content_processed = False
        self.preview_timer.start(400)

    def _on_preset_change(self, preset_name):
        if preset_name in TemplateManager.PRESETS:
            preset = TemplateManager.PRESETS[preset_name]
            self.combo_font.setCurrentText(preset['body_font'])
            self.spin_size.setValue(preset['body_size'])
            color_hex = f"#{preset['heading_color']}"
            self.txt_color.setText(color_hex)
            self.color_preview.setStyleSheet(f"background: {color_hex}; border: 1px solid #000;")
            self.combo_spacing.setCurrentText(str(preset['line_spacing']))

    def _apply_preset(self):
        self._on_preset_change(self.combo_preset.currentText())
        self._create_custom_template()

    def _pick_color(self):
        color = QColorDialog.getColor()
        if color.isValid():
            self.txt_color.setText(color.name())
            self.color_preview.setStyleSheet(f"background: {color.name()}; border: 1px solid #000;")

    def _create_custom_template(self):
        try:
            settings = {
                'body_font': self.combo_font.currentText(),
                'body_size': self.spin_size.value(),
                'heading_font': self.combo_font.currentText(),
                'heading_color': self.txt_color.text().replace('#', ''),
                'line_spacing': float(self.combo_spacing.currentText()),
            }
            path = TemplateManager.get_default_path()
            TemplateManager.create_template(path, settings)
            self.template_path = path
            self.log_msg(f"✅ Template: {settings['body_font']} {settings['body_size']}pt")
            QMessageBox.information(self, "OK", "Template created!")
        except Exception as e:
            self.log_msg(f"❌ {e}")

    def get_preview_html(self, content):
        if not content.strip():
            return self._get_empty_preview()

        font = self.combo_font.currentText() if hasattr(self, 'combo_font') else 'Times New Roman'
        size = self.spin_size.value() if hasattr(self, 'spin_size') else 14
        color = self.txt_color.text().replace('#', '') if hasattr(self, 'txt_color') else '000000'

        try:
            html_content = markdown.markdown(content, extensions=['tables', 'fenced_code', 'nl2br'])
        except Exception:
            html_content = content.replace('\n', '<br>')

        return f"""
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <script>
                MathJax = {{
                    tex: {{ inlineMath: [['$', '$']], displayMath: [['$$', '$$']] }}
                }};
            </script>
            <script src="https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-mml-chtml.js" async></script>
            <style>
                body {{ font-family: '{font}', serif; font-size: {size}pt; padding: 30px; line-height: 1.8; }}
                h1, h2, h3 {{ color: #{color}; }}
                table {{ border-collapse: collapse; width: 100%; margin: 15px 0; }}
                th, td {{ border: 1px solid #ddd; padding: 12px; }}
                th {{ background: #{color}; color: white; }}
                b, strong {{ font-weight: bold; }}
                i, em {{ font-style: italic; }}
                u {{ text-decoration: underline; }}
            </style>
        </head>
        <body>{html_content}</body>
        </html>
        """

    def _get_empty_preview(self):
        return """
        <html>
        <body style="display:flex;justify-content:center;align-items:center;height:100vh;
                     background:linear-gradient(135deg,#667eea,#764ba2);color:white;text-align:center;">
            <div>
                <h2 style="font-size:3em;">📄 Preview</h2>
                <p>Enter text to see preview</p>
                <p style="font-size: 0.9em; margin-top: 20px;">Press <b>F1</b> for help</p>
            </div>
        </body>
        </html>
        """

    def do_update_preview(self):
        content = self.text_editor.toPlainText()
        self.preview.setHtml(self.get_preview_html(content))

    def log_msg(self, msg):
        self.log_console.append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
        sb = self.log_console.verticalScrollBar()
        sb.setValue(sb.maximum())

    def _update_style_info(self, styles):
        """Update style info label"""
        if not styles:
            self.style_info_label.setText("📊 Style info: No formatting detected")
            return
        
        info_parts = []
        if styles.get('has_bold'):
            info_parts.append("**Bold**")
        if styles.get('has_italic'):
            info_parts.append("*Italic*")
        if styles.get('fonts'):
            fonts = ', '.join(list(styles['fonts'])[:3])
            info_parts.append(f"Fonts: {fonts}")
        
        if info_parts:
            self.style_info_label.setText(f"📊 Detected: {' | '.join(info_parts)}")
        else:
            self.style_info_label.setText("📊 Style info: Plain text")

    # ============ PASTE FUNCTIONS ============
    
    def paste_clipboard(self):
        """Standard paste (plain text)"""
        try:
            clipboard_data = ClipboardHandler.get_clipboard_content()
            text = clipboard_data['text']
            
            if not text:
                QMessageBox.warning(self, "Empty", "Clipboard empty!")
                return

            if self.chk_auto_clean.isChecked():
                text = TextCleaner.remove_ai_artifacts(text)
                text = TextCleaner.normalize_latex(text)
            
            if self.chk_auto_mathtype.isChecked():
                text = MathTypeConverter.convert_all(text)
                text = LaTeXEnvironmentFixer.fix_all(text)
            
            if self.chk_auto_table.isChecked():
                text = TableProcessor.fix_tables(text)

            text = TextCleaner.preserve_line_breaks(text)

            self.text_editor.setPlainText(text)
            self._content_processed = True
            self._clipboard_html = None
            self._detected_styles = None
            self._update_style_info(None)
            self.log_msg("📋 Pasted plain text")
            
        except Exception as e:
            QMessageBox.warning(self, "Error", str(e))

    def paste_rich_text(self):
        """Rich paste (preserves formatting)"""
        try:
            clipboard_data = ClipboardHandler.get_clipboard_content()
            
            if clipboard_data['has_formatting'] and clipboard_data['html']:
                # Convert HTML to Markdown
                html = clipboard_data['html']
                self._clipboard_html = html
                
                # Extract styles
                styles = ClipboardHandler.extract_styles_from_html(html)
                self._detected_styles = styles
                self._update_style_info(styles)
                
                # Convert to markdown
                text = ClipboardHandler.html_to_markdown(html)
                
                self.log_msg(f"📋+ Rich paste: HTML detected, formatting preserved")
            else:
                text = clipboard_data['text']
                self._clipboard_html = None
                self._detected_styles = None
                self._update_style_info(None)
                self.log_msg("📋 No rich formatting found, using plain text")
            
            if not text:
                QMessageBox.warning(self, "Empty", "Clipboard empty!")
                return

            # Process
            if self.chk_auto_clean.isChecked():
                text = TextCleaner.remove_ai_artifacts(text)
                text = TextCleaner.normalize_latex(text)
            
            if self.chk_auto_mathtype.isChecked():
                text = MathTypeConverter.convert_all(text)
                text = LaTeXEnvironmentFixer.fix_all(text)
            
            if self.chk_auto_table.isChecked():
                text = TableProcessor.fix_tables(text)

            text = TextCleaner.preserve_line_breaks(text)

            self.text_editor.setPlainText(text)
            self._content_processed = True
            
        except Exception as e:
            QMessageBox.warning(self, "Error", str(e))
            import traceback
            traceback.print_exc()

    def clean_ai(self):
        text = self.text_editor.toPlainText()
        if text:
            self.text_editor.setPlainText(TextCleaner.remove_ai_artifacts(text))
            self.log_msg("🧹 Cleaned")

    def normalize_latex_btn(self):
        text = self.text_editor.toPlainText()
        if text:
            text = TextCleaner.normalize_latex(text)
            text = LaTeXEnvironmentFixer.fix_all(text)
            self.text_editor.setPlainText(text)
            self.log_msg("📐 Normalized")

    def fix_mathtype(self):
        text = self.text_editor.toPlainText()
        if text:
            text = MathTypeConverter.convert_all(text)
            text = LaTeXEnvironmentFixer.fix_all(text)
            self.text_editor.setPlainText(text)
            self.log_msg("🔢 Fixed")

    def fix_tables(self):
        text = self.text_editor.toPlainText()
        if text:
            self.text_editor.setPlainText(TableProcessor.fix_tables(text))
            self.log_msg("📊 Fixed")

    def full_process(self):
        text = self.text_editor.toPlainText()
        if not text:
            QMessageBox.warning(self, "Empty", "No text!")
            return
        
        processed = TextCleaner.full_cleanup(text)
        self.text_editor.setPlainText(processed)
        self._content_processed = True
        self.log_msg("⚡ Full processing done")

    def clear_all(self):
        self.text_editor.clear()
        self.preview.setHtml(self._get_empty_preview())
        self.input_save_path.clear()
        self._content_processed = False
        self._clipboard_html = None
        self._detected_styles = None
        self._update_style_info(None)
        self.log_msg("🗑️ Cleared")

    def browse_save_path(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Save", "Output.docx", "Word (*.docx)")
        if file_path:
            if not file_path.lower().endswith('.docx'):
                file_path += '.docx'
            self.input_save_path.setText(file_path)

    def convert_to_word(self):
        text = self.text_editor.toPlainText().strip()
        save_path = self.input_save_path.text().strip()

        if not text:
            QMessageBox.warning(self, "Empty", "No text!")
            return
        
        if not save_path:
            QMessageBox.warning(self, "No Path", "Select save location!")
            return

        self.log_msg("⏳ Converting...")
        self.btn_convert.setEnabled(False)
        QApplication.processEvents()

        try:
            if not self._content_processed:
                if self.chk_fix_mathtype.isChecked():
                    text = MathTypeConverter.convert_all(text)
                    text = LaTeXEnvironmentFixer.fix_all(text)
                
                if self.chk_fix_tables.isChecked():
                    text = TableProcessor.fix_tables(text)
                
                if self.chk_preserve_breaks.isChecked():
                    text = TextCleaner.preserve_line_breaks(text)

            pandoc_args = ['--standalone', '--wrap=preserve']
            
            if (self.chk_use_template.isChecked() and 
                self.template_path and os.path.exists(self.template_path)):
                pandoc_args.append(f'--reference-doc={self.template_path}')

            # Choose format based on HTML option
            if self.chk_use_html.isChecked():
                # Use markdown with better HTML support
                input_format = 'markdown+raw_html+pipe_tables+tex_math_dollars+tex_math_single_backslash'
            else:
                input_format = 'markdown+pipe_tables+tex_math_dollars+tex_math_single_backslash'

            pypandoc.convert_text(
                text, 'docx',
                format=input_format,
                outputfile=save_path,
                extra_args=pandoc_args
            )

            self.log_msg(f"✅ Success: {save_path}")

            reply = QMessageBox.question(
                self, "Done", f"Created!\n{save_path}\n\nOpen?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            
            if reply == QMessageBox.StandardButton.Yes:
                QDesktopServices.openUrl(QUrl.fromLocalFile(save_path))

        except Exception as e:
            self.log_msg(f"❌ {e}")
            QMessageBox.critical(self, "Error", str(e))
        
        finally:
            self.btn_convert.setEnabled(True)


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    app.setFont(QFont("Segoe UI", 10))
    window = MarkdownToWordApp()
    window.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
    
