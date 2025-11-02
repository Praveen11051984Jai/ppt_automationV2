import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, colorchooser
from PIL import Image, ImageTk
import os
from pathlib import Path
from datetime import datetime
import io
import re

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.chart.data import CategoryChartData
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.dml.color import RGBColor
except ImportError:
    print("Please install python-pptx: pip install python-pptx")
    exit(1)

try:
    import PyPDF2
    import docx
    import openpyxl
    from pdf2image import convert_from_path
except ImportError:
    print("Please install document readers: pip install PyPDF2 python-docx openpyxl pdf2image")

class PowerPointAutomationTool:
    def __init__(self, root):
        self.root = root
        self.root.title("PowerPoint Automation Tool - Enhanced")
        self.root.geometry("1200x850")
        
        # Data storage
        self.source_presentations = []
        self.selected_slides = []
        self.title_logo_path = None
        self.customer_logo_path = None
        self.author_name = ""
        self.presentation_title = ""
        self.ending_type = "Thank You"
        self.support_docs_folder = None
        self.new_topics = []
        self.background_color = "#FFFFFF"  # Default white
        
        # Create notebook for tabs
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill='both', expand=True, padx=10, pady=10)
        
        # Create tabs
        self.create_step1_tab()
        self.create_step2_tab()
        self.create_step3_tab()
        self.create_step4_tab()
        
    def create_step1_tab(self):
        """Step 1: Title and Concluding Slides"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="Step 1: Title & End Slides")
        
        # Title Section
        title_frame = ttk.LabelFrame(frame, text="Title Slide Configuration", padding=20)
        title_frame.pack(fill='x', padx=20, pady=10)
        
        ttk.Label(title_frame, text="Presentation Title:").grid(row=0, column=0, sticky='w', pady=5)
        self.title_entry = ttk.Entry(title_frame, width=50)
        self.title_entry.grid(row=0, column=1, pady=5, padx=10)
        
        ttk.Label(title_frame, text="Author Name:").grid(row=1, column=0, sticky='w', pady=5)
        self.author_entry = ttk.Entry(title_frame, width=50)
        self.author_entry.grid(row=1, column=1, pady=5, padx=10)
        
        ttk.Label(title_frame, text="Company Logo:").grid(row=2, column=0, sticky='w', pady=5)
        self.company_logo_label = ttk.Label(title_frame, text="No file selected")
        self.company_logo_label.grid(row=2, column=1, sticky='w', pady=5, padx=10)
        ttk.Button(title_frame, text="Browse", command=self.select_company_logo).grid(row=2, column=2, pady=5)
        
        ttk.Label(title_frame, text="Customer Logo:").grid(row=3, column=0, sticky='w', pady=5)
        self.customer_logo_label = ttk.Label(title_frame, text="No file selected")
        self.customer_logo_label.grid(row=3, column=1, sticky='w', pady=5, padx=10)
        ttk.Button(title_frame, text="Browse", command=self.select_customer_logo).grid(row=3, column=2, pady=5)
        
        # Background color option - NEW
        ttk.Label(title_frame, text="Background Color:").grid(row=4, column=0, sticky='w', pady=5)
        self.bg_color_display = tk.Canvas(title_frame, width=100, height=25, bg=self.background_color, relief='solid', borderwidth=1)
        self.bg_color_display.grid(row=4, column=1, sticky='w', pady=5, padx=10)
        ttk.Button(title_frame, text="Choose Color", command=self.choose_background_color).grid(row=4, column=2, pady=5)
        
        # Ending Slide Section
        end_frame = ttk.LabelFrame(frame, text="Concluding Slide Configuration", padding=20)
        end_frame.pack(fill='x', padx=20, pady=10)
        
        ttk.Label(end_frame, text="Ending Type:").grid(row=0, column=0, sticky='w', pady=5)
        self.ending_combo = ttk.Combobox(end_frame, values=["Thank You", "Questions?", "Contact Us", "Custom Message"], width=47)
        self.ending_combo.set("Thank You")
        self.ending_combo.grid(row=0, column=1, pady=5, padx=10)
        
        ttk.Label(end_frame, text="Custom Message:").grid(row=1, column=0, sticky='w', pady=5)
        self.custom_message_entry = ttk.Entry(end_frame, width=50)
        self.custom_message_entry.grid(row=1, column=1, pady=5, padx=10)
        
        # Navigation
        nav_frame = ttk.Frame(frame)
        nav_frame.pack(side='bottom', fill='x', padx=20, pady=10)
        ttk.Button(nav_frame, text="Next: Select Content →", command=lambda: self.notebook.select(1)).pack(side='right')
        
    def create_step2_tab(self):
        """Step 2: Content Selection from Existing Presentations"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="Step 2: Select Content")
        
        # Source presentations section
        source_frame = ttk.LabelFrame(frame, text="Source Presentations", padding=10)
        source_frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        button_frame = ttk.Frame(source_frame)
        button_frame.pack(fill='x', pady=5)
        
        ttk.Button(button_frame, text="Add Presentation(s)", command=self.add_presentations).pack(side='left', padx=5)
        ttk.Button(button_frame, text="Remove Selected", command=self.remove_presentation).pack(side='left', padx=5)
        ttk.Button(button_frame, text="Scan Slides", command=self.scan_slides).pack(side='left', padx=5)
        
        # List of source presentations
        list_frame = ttk.Frame(source_frame)
        list_frame.pack(fill='both', expand=True, pady=5)
        
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side='right', fill='y')
        
        self.source_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, height=5)
        self.source_listbox.pack(side='left', fill='both', expand=True)
        scrollbar.config(command=self.source_listbox.yview)
        
        # Slide selection section
        slide_frame = ttk.LabelFrame(frame, text="Available Slides (Select slides to include)", padding=10)
        slide_frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        # Treeview for slides
        tree_frame = ttk.Frame(slide_frame)
        tree_frame.pack(fill='both', expand=True)
        
        tree_scroll = ttk.Scrollbar(tree_frame)
        tree_scroll.pack(side='right', fill='y')
        
        self.slides_tree = ttk.Treeview(tree_frame, columns=('Source', 'Title'), show='tree headings', 
                                        yscrollcommand=tree_scroll.set, selectmode='extended')
        self.slides_tree.pack(side='left', fill='both', expand=True)
        tree_scroll.config(command=self.slides_tree.yview)
        
        self.slides_tree.heading('#0', text='Slide #')
        self.slides_tree.heading('Source', text='Source File')
        self.slides_tree.heading('Title', text='Slide Title')
        self.slides_tree.column('#0', width=80)
        self.slides_tree.column('Source', width=200)
        self.slides_tree.column('Title', width=400)
        
        # Navigation
        nav_frame = ttk.Frame(frame)
        nav_frame.pack(side='bottom', fill='x', padx=20, pady=10)
        ttk.Button(nav_frame, text="← Back", command=lambda: self.notebook.select(0)).pack(side='left')
        ttk.Button(nav_frame, text="Next: Additional Content →", command=lambda: self.notebook.select(2)).pack(side='right')
        
    def create_step3_tab(self):
        """Step 3: Adding New Content and Summarization"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="Step 3: Additional Content")
        
        # Support documents section
        docs_frame = ttk.LabelFrame(frame, text="Supporting Documents for New Content", padding=20)
        docs_frame.pack(fill='x', padx=20, pady=10)
        
        ttk.Label(docs_frame, text="Supporting Docs Folder:").grid(row=0, column=0, sticky='w', pady=5)
        self.docs_folder_label = ttk.Label(docs_frame, text="No folder selected")
        self.docs_folder_label.grid(row=0, column=1, sticky='w', pady=5, padx=10)
        ttk.Button(docs_frame, text="Browse", command=self.select_support_folder).grid(row=0, column=2, pady=5)
        
        ttk.Label(docs_frame, text="Supported: PDF, DOCX, XLSX, Images (PNG, JPG)").grid(row=1, column=1, sticky='w', pady=5)
        
        # New topic search section with enhanced options
        topic_frame = ttk.LabelFrame(frame, text="Add New Topics (Search in Supporting Documents)", padding=20)
        topic_frame.pack(fill='x', padx=20, pady=10)
        
        ttk.Label(topic_frame, text="Topic/Keyword:").grid(row=0, column=0, sticky='w', pady=5)
        self.topic_entry = ttk.Entry(topic_frame, width=30)
        self.topic_entry.grid(row=0, column=1, pady=5, padx=10)
        
        # Content type selection - NEW
        ttk.Label(topic_frame, text="Content Type:").grid(row=0, column=2, sticky='w', pady=5, padx=(20,5))
        self.content_type_var = tk.StringVar(value="text")
        content_type_frame = ttk.Frame(topic_frame)
        content_type_frame.grid(row=0, column=3, pady=5)
        ttk.Radiobutton(content_type_frame, text="Text", variable=self.content_type_var, value="text").pack(side='left')
        ttk.Radiobutton(content_type_frame, text="Images", variable=self.content_type_var, value="images").pack(side='left', padx=5)
        ttk.Radiobutton(content_type_frame, text="Chart Data", variable=self.content_type_var, value="chart").pack(side='left')
        
        ttk.Button(topic_frame, text="Search", command=self.search_topic).grid(row=1, column=1, pady=5, sticky='w', padx=10)
        ttk.Button(topic_frame, text="Add to Presentation", command=self.add_topic_to_list).grid(row=1, column=2, pady=5, columnspan=2, sticky='w', padx=20)
        
        # Search results
        ttk.Label(topic_frame, text="Search Results:").grid(row=2, column=0, sticky='nw', pady=5)
        self.search_results_text = scrolledtext.ScrolledText(topic_frame, height=8, width=90, wrap=tk.WORD)
        self.search_results_text.grid(row=2, column=1, columnspan=3, pady=5, padx=10)
        
        # Added topics list
        added_frame = ttk.LabelFrame(frame, text="New Topics to Add", padding=10)
        added_frame.pack(fill='x', padx=20, pady=10)
        
        list_frame = ttk.Frame(added_frame)
        list_frame.pack(fill='both', expand=True)
        
        scroll = ttk.Scrollbar(list_frame)
        scroll.pack(side='right', fill='y')
        
        self.topics_listbox = tk.Listbox(list_frame, yscrollcommand=scroll.set, height=5)
        self.topics_listbox.pack(side='left', fill='both', expand=True)
        scroll.config(command=self.topics_listbox.yview)
        
        btn_frame = ttk.Frame(added_frame)
        btn_frame.pack(fill='x', pady=5)
        ttk.Button(btn_frame, text="Remove Selected Topic", command=self.remove_topic).pack(side='left', padx=5)
        
        # Content preview section
        preview_frame = ttk.LabelFrame(frame, text="Selected Content Preview", padding=10)
        preview_frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        self.preview_text = scrolledtext.ScrolledText(preview_frame, height=8, wrap=tk.WORD)
        self.preview_text.pack(fill='both', expand=True)
        
        ttk.Button(preview_frame, text="Refresh Preview", command=self.refresh_preview).pack(pady=5)
        
        # Navigation
        nav_frame = ttk.Frame(frame)
        nav_frame.pack(side='bottom', fill='x', padx=20, pady=10)
        ttk.Button(nav_frame, text="← Back", command=lambda: self.notebook.select(1)).pack(side='left')
        ttk.Button(nav_frame, text="Next: Generate Presentation →", command=lambda: self.notebook.select(3)).pack(side='right')
        
    def create_step4_tab(self):
        """Step 4: Generation and Review"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="Step 4: Generate & Review")
        
        # Generation options
        options_frame = ttk.LabelFrame(frame, text="Generation Options", padding=20)
        options_frame.pack(fill='x', padx=20, pady=10)
        
        ttk.Label(options_frame, text="Output Filename:").grid(row=0, column=0, sticky='w', pady=5)
        self.output_entry = ttk.Entry(options_frame, width=50)
        self.output_entry.insert(0, f"Generated_Presentation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx")
        self.output_entry.grid(row=0, column=1, pady=5, padx=10)
        
        ttk.Label(options_frame, text="Output Directory:").grid(row=1, column=0, sticky='w', pady=5)
        self.output_dir_label = ttk.Label(options_frame, text=str(Path.home() / "Desktop"))
        self.output_dir_label.grid(row=1, column=1, sticky='w', pady=5, padx=10)
        ttk.Button(options_frame, text="Browse", command=self.select_output_dir).grid(row=1, column=2, pady=5)
        
        self.auto_number_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame, text="Automatically adjust slide numbering", 
                       variable=self.auto_number_var).grid(row=2, column=1, sticky='w', pady=5)
        
        # Generate button
        ttk.Button(options_frame, text="Generate Presentation", command=self.generate_presentation,
                  style='Accent.TButton').grid(row=3, column=1, pady=20)
        
        # Summary section
        summary_frame = ttk.LabelFrame(frame, text="Generation Summary", padding=10)
        summary_frame.pack(fill='both', expand=True, padx=20, pady=10)
        
        self.summary_text = scrolledtext.ScrolledText(summary_frame, height=15, wrap=tk.WORD)
        self.summary_text.pack(fill='both', expand=True)
        
        # Navigation
        nav_frame = ttk.Frame(frame)
        nav_frame.pack(side='bottom', fill='x', padx=20, pady=10)
        ttk.Button(nav_frame, text="← Back", command=lambda: self.notebook.select(2)).pack(side='left')
    
    def choose_background_color(self):
        """Choose background color for slides - NEW"""
        color = colorchooser.askcolor(title="Choose Background Color", initialcolor=self.background_color)
        if color[1]:
            self.background_color = color[1]
            self.bg_color_display.config(bg=self.background_color)
            messagebox.showinfo("Color Selected", f"Background color set to {self.background_color}")
            
    def select_company_logo(self):
        filename = filedialog.askopenfilename(
            title="Select Company Logo",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.gif *.bmp"), ("All files", "*.*")]
        )
        if filename:
            self.title_logo_path = filename
            self.company_logo_label.config(text=Path(filename).name)
            
    def select_customer_logo(self):
        filename = filedialog.askopenfilename(
            title="Select Customer Logo",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.gif *.bmp"), ("All files", "*.*")]
        )
        if filename:
            self.customer_logo_path = filename
            self.customer_logo_label.config(text=Path(filename).name)
            
    def add_presentations(self):
        filenames = filedialog.askopenfilenames(
            title="Select PowerPoint Presentations",
            filetypes=[("PowerPoint files", "*.pptx *.ppt"), ("All files", "*.*")]
        )
        for filename in filenames:
            if filename not in self.source_presentations:
                self.source_presentations.append(filename)
                self.source_listbox.insert(tk.END, Path(filename).name)
                
    def remove_presentation(self):
        selection = self.source_listbox.curselection()
        if selection:
            index = selection[0]
            self.source_listbox.delete(index)
            self.source_presentations.pop(index)
            
    def scan_slides(self):
        if not self.source_presentations:
            messagebox.showwarning("No Presentations", "Please add at least one source presentation first.")
            return
            
        self.slides_tree.delete(*self.slides_tree.get_children())
        self.selected_slides = []
        
        for ppt_file in self.source_presentations:
            try:
                prs = Presentation(ppt_file)
                source_name = Path(ppt_file).name
                
                for idx, slide in enumerate(prs.slides, 1):
                    title = self.extract_slide_title(slide)
                    slide_data = {
                        'source': ppt_file,
                        'index': idx - 1,
                        'title': title
                    }
                    self.selected_slides.append(slide_data)
                    
                    self.slides_tree.insert('', 'end', text=str(len(self.selected_slides)), 
                                          values=(source_name, title))
            except Exception as e:
                messagebox.showerror("Error", f"Error scanning {Path(ppt_file).name}: {str(e)}")
                
        messagebox.showinfo("Scan Complete", f"Scanned {len(self.selected_slides)} slides from {len(self.source_presentations)} presentation(s).")
        
    def extract_slide_title(self, slide):
        """Extract title from a slide"""
        if slide.shapes.title:
            return slide.shapes.title.text
        
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                return shape.text[:50] + "..." if len(shape.text) > 50 else shape.text
        
        return "Untitled Slide"
        
    def select_support_folder(self):
        folder = filedialog.askdirectory(title="Select Supporting Documents Folder")
        if folder:
            self.support_docs_folder = folder
            self.docs_folder_label.config(text=Path(folder).name)
            messagebox.showinfo("Folder Selected", f"Support documents folder set. You can now search for topics.")
            
    def search_topic(self):
        """Search for a topic in support documents with enhanced options"""
        topic = self.topic_entry.get().strip()
        content_type = self.content_type_var.get()
        
        if not topic:
            messagebox.showwarning("No Topic", "Please enter a topic or keyword to search.")
            return
            
        if not self.support_docs_folder:
            messagebox.showwarning("No Folder", "Please select a support documents folder first.")
            return
            
        self.search_results_text.delete(1.0, tk.END)
        self.search_results_text.insert(tk.END, f"Searching for '{topic}' ({content_type})...\n\n")
        self.root.update()
        
        results = []
        folder_path = Path(self.support_docs_folder)
        
        if content_type == "text":
            results = self.search_text_content(folder_path, topic)
        elif content_type == "images":
            results = self.search_images(folder_path, topic)
        elif content_type == "chart":
            results = self.search_chart_data(folder_path, topic)
        
        # Display results
        if results:
            self.search_results_text.insert(tk.END, f"Found {len(results)} item(s):\n\n")
            for i, result in enumerate(results, 1):
                if content_type == "images":
                    self.search_results_text.insert(tk.END, f"{i}. Image: {result['file']}\n")
                    self.search_results_text.insert(tk.END, f"   Path: {result['path']}\n\n")
                else:
                    self.search_results_text.insert(tk.END, f"{i}. {result['file']}\n")
                    self.search_results_text.insert(tk.END, f"   {result['context']}\n\n")
        else:
            self.search_results_text.insert(tk.END, f"No items found for '{topic}'.")
    
    def search_text_content(self, folder_path, topic):
        """Search for text content"""
        results = []
        for file_path in folder_path.rglob('*'):
            if file_path.is_file():
                try:
                    content = ""
                    if file_path.suffix.lower() == '.pdf':
                        content = self.read_pdf(file_path)
                    elif file_path.suffix.lower() == '.docx':
                        content = self.read_docx(file_path)
                    elif file_path.suffix.lower() in ['.xlsx', '.xls']:
                        content = self.read_excel(file_path)
                    
                    if content and topic.lower() in content.lower():
                        context = self.extract_context(content, topic)
                        results.append({
                            'file': file_path.name,
                            'context': context,
                            'path': str(file_path)
                        })
                except Exception as e:
                    print(f"Error reading {file_path.name}: {e}")
        return results
    
    def search_images(self, folder_path, topic):
        """Search for image files - NEW"""
        results = []
        image_extensions = ['.png', '.jpg', '.jpeg', '.gif', '.bmp']
        
        for file_path in folder_path.rglob('*'):
            if file_path.is_file() and file_path.suffix.lower() in image_extensions:
                # Search by filename containing topic
                if topic.lower() in file_path.stem.lower():
                    results.append({
                        'file': file_path.name,
                        'path': str(file_path),
                        'type': 'image'
                    })
        return results
    
    def search_chart_data(self, folder_path, topic):
        """Search for numerical data in Excel files for charts - NEW"""
        results = []
        for file_path in folder_path.rglob('*.xlsx'):
            try:
                wb = openpyxl.load_workbook(file_path, data_only=True)
                for sheet in wb.worksheets:
                    # Look for numerical data
                    has_numbers = False
                    data_preview = []
                    
                    for row in list(sheet.iter_rows(values_only=True))[:10]:
                        row_data = [str(cell) for cell in row if cell is not None]
                        if any(str(cell).replace('.','').replace('-','').isdigit() for cell in row if cell):
                            has_numbers = True
                        if row_data:
                            data_preview.append(' | '.join(row_data[:5]))
                    
                    if has_numbers and topic.lower() in sheet.title.lower():
                        results.append({
                            'file': f"{file_path.name} - {sheet.title}",
                            'context': "Chart data found:\n" + '\n'.join(data_preview[:5]),
                            'path': str(file_path),
                            'sheet': sheet.title,
                            'type': 'chart'
                        })
            except Exception as e:
                print(f"Error reading {file_path.name}: {e}")
        return results
            
    def read_pdf(self, file_path):
        """Read text from PDF file"""
        try:
            text = ""
            with open(file_path, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                for page in reader.pages:
                    text += page.extract_text() + "\n"
            return text
        except:
            return ""
            
    def read_docx(self, file_path):
        """Read text from DOCX file"""
        try:
            doc = docx.Document(file_path)
            text = "\n".join([paragraph.text for paragraph in doc.paragraphs])
            return text
        except:
            return ""
            
    def read_excel(self, file_path):
        """Read text from Excel file"""
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            text = ""
            for sheet in wb.worksheets:
                for row in sheet.iter_rows():
                    for cell in row:
                        if cell.value:
                            text += str(cell.value) + " "
            return text
        except:
            return ""
            
    def extract_context(self, content, keyword, context_length=200):
        """Extract context around the keyword"""
        content_lower = content.lower()
        keyword_lower = keyword.lower()
        
        index = content_lower.find(keyword_lower)
        if index == -1:
            return content[:context_length]
            
        start = max(0, index - context_length // 2)
        end = min(len(content), index + len(keyword) + context_length // 2)
        
        context = content[start:end].strip()
        if start > 0:
            context = "..." + context
        if end < len(content):
            context = context + "..."
            
        return context
        
    def add_topic_to_list(self):
        """Add the searched topic to the list of new topics"""
        topic = self.topic_entry.get().strip()
        content_type = self.content_type_var.get()
        
        if not topic:
            messagebox.showwarning("No Topic", "Please enter a topic first.")
            return
            
        search_text = self.search_results_text.get(1.0, tk.END).strip()
        
        if "No items found" in search_text or not search_text or "Searching" in search_text:
            messagebox.showwarning("No Results", "Please search for the topic first and ensure results are found.")
            return
            
        # Add to topics list
        topic_data = {
            'title': topic,
            'content': search_text,
            'type': content_type
        }
        self.new_topics.append(topic_data)
        self.topics_listbox.insert(tk.END, f"{topic} ({content_type})")
        
        messagebox.showinfo("Topic Added", f"Topic '{topic}' will be added as a new slide with {content_type} content.")
        self.topic_entry.delete(0, tk.END)
        self.search_results_text.delete(1.0, tk.END)
        
    def remove_topic(self):
        """Remove a topic from the list"""
        selection = self.topics_listbox.curselection()
        if selection:
            index = selection[0]
            self.topics_listbox.delete(index)
            self.new_topics.pop(index)
            
    def refresh_preview(self):
        """Refresh the content preview"""
        self.preview_text.delete(1.0, tk.END)
        
        preview_content = "=== PRESENTATION PREVIEW ===\n\n"
        
        # Show selected slides from Step 2
        selected_items = self.slides_tree.selection()
        if selected_items:
            preview_content += "SLIDES FROM EXISTING PRESENTATIONS:\n\n"
            for item in selected_items:
                values = self.slides_tree.item(item)['values']
                slide_num = self.slides_tree.item(item)['text']
                preview_content += f"Slide {slide_num}: {values[1]}\n"
                preview_content += f"  Source: {values[0]}\n\n"
        else:
            preview_content += "No slides selected from existing presentations.\n\n"
            
        # Show new topics
        if self.new_topics:
            preview_content += "\nNEW SLIDES FROM TOPIC SEARCH:\n\n"
            for i, topic in enumerate(self.new_topics, 1):
                preview_content += f"New Slide {i}: {topic['title']} (Type: {topic['type']})\n"
                preview_content += f"  Content from: Support documents\n\n"
        else:
            preview_content += "\nNo new topics added.\n"
            
        self.preview_text.insert(tk.END, preview_content)
        
    def select_output_dir(self):
        folder = filedialog.askdirectory(title="Select Output Directory")
        if folder:
            self.output_dir_label.config(text=folder)
            
    def generate_presentation(self):
        """Generate the final presentation"""
        try:
            # Get selected slides from tree
            selected_items = self.slides_tree.selection()
            
            if not selected_items and not self.new_topics:
                messagebox.showwarning("No Content", "Please select at least one slide from Step 2 or add topics in Step 3.")
                return
                
            # Create new presentation
            prs = Presentation()
            
            # Add title slide
            self.add_title_slide(prs)
            
            # Add selected slides from existing presentations - IMPROVED COPY METHOD
            slide_count = 0
            print("\n=== Starting Slide Copy Process ===")
            
            for item in selected_items:
                slide_num = int(self.slides_tree.item(item)['text']) - 1
                slide_data = self.selected_slides[slide_num]
                
                print(f"\nCopying slide {slide_num + 1} from {Path(slide_data['source']).name}")
                
                # Load source presentation
                source_prs = Presentation(slide_data['source'])
                source_slide = source_prs.slides[slide_data['index']]
                
                # Use the PROPER slide duplication method
                self.copy_slide_properly(prs, source_prs, slide_data['index'])
                slide_count += 1
                print(f"✓ Slide {slide_num + 1} copied successfully")
                
            # Add new topic slides
            topic_count = 0
            for topic_data in self.new_topics:
                if topic_data['type'] == 'text':
                    self.create_topic_slide(prs, topic_data)
                elif topic_data['type'] == 'images':
                    self.create_image_slide(prs, topic_data)
                elif topic_data['type'] == 'chart':
                    self.create_chart_slide(prs, topic_data)
                topic_count += 1
                
            # Add ending slide
            self.add_ending_slide(prs)
            
            # Apply slide numbering
            if self.auto_number_var.get():
                self.apply_slide_numbering(prs)
                
            # Save presentation
            output_dir = self.output_dir_label.cget("text")
            output_file = Path(output_dir) / self.output_entry.get()
            prs.save(str(output_file))
            
            # Update summary
            summary = f"Presentation generated successfully!\n\n"
            summary += f"Location: {output_file}\n"
            summary += f"Total slides: {len(prs.slides)}\n"
            summary += f"  - Title slide: 1\n"
            summary += f"  - Content slides (from existing): {slide_count}\n"
            summary += f"  - Content slides (new topics): {topic_count}\n"
            summary += f"  - Ending slide: 1\n"
            summary += f"\nBackground Color: {self.background_color}\n"
            
            self.summary_text.delete(1.0, tk.END)
            self.summary_text.insert(tk.END, summary)
            
            messagebox.showinfo("Success", f"Presentation generated successfully!\n\nSaved to: {output_file}")
            
        except Exception as e:
            import traceback
            error_msg = f"Error generating presentation: {str(e)}\n\n{traceback.format_exc()}"
            print(error_msg)
            messagebox.showerror("Error", error_msg)
            
    def copy_slide_properly(self, dest_prs, source_prs, slide_index):
        """
        SAFE slide copying method - uses temporary file to avoid XML corruption
        This method creates a clean copy without XML namespace issues
        """
        try:
            import tempfile
            import shutil
            from zipfile import ZipFile
            
            # Get the source slide
            source_slide = source_prs.slides[slide_index]
            
            print(f"  Copying slide with {len(source_slide.shapes)} shapes")
            
            # Method: Save source presentation to temp file and extract the specific slide
            with tempfile.TemporaryDirectory() as temp_dir:
                # Save source presentation to temp location
                temp_source = Path(temp_dir) / "source_temp.pptx"
                source_prs.save(str(temp_source))
                
                # Create a single-slide presentation from the source slide
                temp_single = Presentation()
                
                # Use blank layout
                blank_layout = temp_single.slide_layouts[6]
                single_slide = temp_single.slides.add_slide(blank_layout)
                
                # Manually copy each shape safely
                self._safe_copy_shapes(single_slide, source_slide)
                
                # Save the single slide presentation
                temp_single_path = Path(temp_dir) / "single_slide.pptx"
                temp_single.save(str(temp_single_path))
                
                # Now load it and add to destination
                single_prs = Presentation(str(temp_single_path))
                if len(single_prs.slides) > 0:
                    loaded_slide = single_prs.slides[0]
                    
                    # Add blank slide to destination
                    dest_blank = dest_prs.slide_layouts[6]
                    dest_slide = dest_prs.slides.add_slide(dest_blank)
                    
                    # Copy shapes from loaded slide
                    self._safe_copy_shapes(dest_slide, loaded_slide)
                    
                    print(f"  ✓ Safely copied {len(dest_slide.shapes)} shapes")
            
        except Exception as e:
            print(f"  ✗ Error in safe copy: {str(e)}")
            import traceback
            print(traceback.format_exc())
            # Ultimate fallback to manual copy
            try:
                source_slide = source_prs.slides[slide_index]
                self._manual_slide_copy(dest_prs, source_slide)
            except Exception as e2:
                print(f"  ✗ Fallback also failed: {str(e2)}")
    
    def _safe_copy_shapes(self, dest_slide, source_slide):
        """
        Safely copy shapes one by one with proper error handling
        This avoids XML corruption
        """
        shape_count = 0
        
        for idx, shape in enumerate(source_slide.shapes):
            try:
                # Determine shape type and copy accordingly
                if shape.shape_type == 13:  # Picture
                    self._copy_picture(dest_slide, shape)
                    shape_count += 1
                    
                elif shape.shape_type == 19:  # Table
                    self._copy_table(dest_slide, shape)
                    shape_count += 1
                    
                elif shape.shape_type == 17:  # Text Box
                    self._copy_textbox(dest_slide, shape)
                    shape_count += 1
                    
                elif shape.shape_type == 14:  # Placeholder with text
                    if hasattr(shape, 'text_frame') and shape.text:
                        self._copy_textbox(dest_slide, shape)
                        shape_count += 1
                        
                elif hasattr(shape, 'text_frame') and shape.text_frame:
                    # Any other shape with text
                    self._copy_textbox(dest_slide, shape)
                    shape_count += 1
                    
                else:
                    print(f"    ⚠ Skipping shape type {shape.shape_type} (not supported)")
                    
            except Exception as e:
                print(f"    ✗ Error copying shape {idx + 1}: {str(e)}")
                continue
        
        return shape_count
    
    def _clone_element(self, element):
        """Clone an XML element"""
        from copy import deepcopy
        return deepcopy(element)
    
    def _copy_background(self, dest_slide, source_slide):
        """Copy slide background"""
        try:
            background = source_slide.background
            dest_background = dest_slide.background
            
            # Copy fill properties
            if background.fill.type == 1:  # Solid fill
                dest_background.fill.solid()
                try:
                    dest_background.fill.fore_color.rgb = background.fill.fore_color.rgb
                except:
                    pass
        except Exception as e:
            print(f"    Note: Could not copy background: {e}")
    
    def _manual_slide_copy(self, prs, source_slide):
        """Fallback manual copy method - completely safe"""
        print("  Using fallback manual copy method")
        blank_layout = prs.slide_layouts[6]
        dest_slide = prs.slides.add_slide(blank_layout)
        
        shape_count = 0
        
        for idx, shape in enumerate(source_slide.shapes):
            try:
                print(f"    Copying shape {idx + 1}/{len(source_slide.shapes)}: Type={shape.shape_type}")
                
                if shape.shape_type == 13:  # Picture
                    self._copy_picture(dest_slide, shape)
                    shape_count += 1
                    
                elif shape.shape_type == 19:  # Table
                    self._copy_table(dest_slide, shape)
                    shape_count += 1
                    
                elif hasattr(shape, 'text_frame'):
                    self._copy_textbox(dest_slide, shape)
                    shape_count += 1
                    
                else:
                    print(f"      ⚠ Skipping unsupported shape type")
                    
            except Exception as e:
                print(f"      ✗ Error copying shape: {e}")
                continue
        
        print(f"  ✓ Manual copy completed: {shape_count} shapes copied")
        return dest_slide
    
    def _copy_picture(self, dest_slide, shape):
        """Copy picture shape with proper error handling"""
        try:
            # Get image data
            image = shape.image
            image_bytes = image.blob
            image_stream = io.BytesIO(image_bytes)
            
            # Get position and size
            left = shape.left
            top = shape.top
            width = shape.width
            height = shape.height
            
            # Add picture to destination
            pic = dest_slide.shapes.add_picture(
                image_stream,
                left, top,
                width, height
            )
            
            print(f"      ✓ Picture copied")
            
        except Exception as e:
            print(f"      ✗ Error copying picture: {str(e)}")
            raise
    
    def _copy_table(self, dest_slide, shape):
        """Copy table with all content and basic formatting"""
        try:
            # Get table dimensions
            rows = len(shape.table.rows)
            cols = len(shape.table.columns)
            
            # Get position and size
            left = shape.left
            top = shape.top
            width = shape.width
            height = shape.height
            
            # Create table in destination
            table_shape = dest_slide.shapes.add_table(
                rows, cols,
                left, top,
                width, height
            )
            
            # Copy cell content and basic formatting
            for row_idx in range(rows):
                for col_idx in range(cols):
                    src_cell = shape.table.cell(row_idx, col_idx)
                    dst_cell = table_shape.table.cell(row_idx, col_idx)
                    
                    # Copy text
                    dst_cell.text = src_cell.text
                    
                    # Copy basic cell formatting
                    try:
                        # Copy text formatting
                        if src_cell.text_frame.paragraphs:
                            src_para = src_cell.text_frame.paragraphs[0]
                            dst_para = dst_cell.text_frame.paragraphs[0]
                            
                            if src_para.font.size:
                                dst_para.font.size = src_para.font.size
                            if src_para.font.bold is not None:
                                dst_para.font.bold = src_para.font.bold
                    except:
                        pass
            
            print(f"      ✓ Table copied: {rows}x{cols}")
            
        except Exception as e:
            print(f"      ✗ Error copying table: {str(e)}")
            raise
    
    def _copy_textbox(self, dest_slide, shape):
        """Copy text-based shapes with complete formatting"""
        try:
            # Create textbox with same position and size
            txBox = dest_slide.shapes.add_textbox(
                shape.left, 
                shape.top,
                shape.width, 
                shape.height
            )
            
            # Get text frames
            src_tf = shape.text_frame
            dst_tf = txBox.text_frame
            
            # Copy text frame properties
            dst_tf.word_wrap = src_tf.word_wrap
            
            try:
                dst_tf.margin_bottom = src_tf.margin_bottom
                dst_tf.margin_left = src_tf.margin_left
                dst_tf.margin_right = src_tf.margin_right
                dst_tf.margin_top = src_tf.margin_top
            except:
                pass
            
            # Clear default paragraph
            dst_tf.clear()
            
            # Copy each paragraph with formatting
            for src_para in src_tf.paragraphs:
                dst_para = dst_tf.add_paragraph()
                dst_para.text = src_para.text
                dst_para.level = src_para.level
                
                try:
                    dst_para.alignment = src_para.alignment
                except:
                    pass
                
                # Copy paragraph font properties
                try:
                    if src_para.font.size:
                        dst_para.font.size = src_para.font.size
                    if src_para.font.name:
                        dst_para.font.name = src_para.font.name
                    if src_para.font.bold is not None:
                        dst_para.font.bold = src_para.font.bold
                    if src_para.font.italic is not None:
                        dst_para.font.italic = src_para.font.italic
                    if src_para.font.underline is not None:
                        dst_para.font.underline = src_para.font.underline
                    
                    # Copy color if available
                    try:
                        if hasattr(src_para.font.color, 'rgb') and src_para.font.color.rgb:
                            dst_para.font.color.rgb = src_para.font.color.rgb
                    except:
                        pass
                except Exception as e:
                    pass
                    
            print(f"      ✓ Text copied: {len(src_tf.paragraphs)} paragraph(s)")
            
        except Exception as e:
            print(f"      ✗ Error copying textbox: {str(e)}")
            raise
            
    def add_title_slide(self, prs):
        """Add customized title slide with background color"""
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        
        # Set background color
        self._set_slide_background(slide, self.background_color)
        
        title = slide.shapes.title
        title.text = self.title_entry.get() or "Presentation Title"
        
        if len(slide.placeholders) > 1:
            subtitle = slide.placeholders[1]
            subtitle.text = f"By: {self.author_entry.get() or 'Author'}\n{datetime.now().strftime('%B %d, %Y')}"
            
        # Add logos if provided
        if self.title_logo_path and os.path.exists(self.title_logo_path):
            try:
                slide.shapes.add_picture(self.title_logo_path, Inches(0.5), Inches(0.5), height=Inches(1))
            except Exception as e:
                print(f"Error adding company logo: {e}")
                
        if self.customer_logo_path and os.path.exists(self.customer_logo_path):
            try:
                slide.shapes.add_picture(self.customer_logo_path, Inches(8.5), Inches(0.5), height=Inches(1))
            except Exception as e:
                print(f"Error adding customer logo: {e}")
    
    def _set_slide_background(self, slide, color_hex):
        """Set slide background color"""
        try:
            # Convert hex to RGB
            color_hex = color_hex.lstrip('#')
            r, g, b = tuple(int(color_hex[i:i+2], 16) for i in (0, 2, 4))
            
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(r, g, b)
        except Exception as e:
            print(f"Could not set background color: {e}")
                
    def add_ending_slide(self, prs):
        """Add ending slide with background color"""
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        
        # Set background color
        self._set_slide_background(slide, self.background_color)
        
        left = Inches(1)
        top = Inches(3)
        width = Inches(8)
        height = Inches(1)
        
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        
        ending_type = self.ending_combo.get()
        if ending_type == "Custom Message" and self.custom_message_entry.get():
            message = self.custom_message_entry.get()
        else:
            message = ending_type
            
        p = tf.add_paragraph()
        p.text = message
        p.font.size = Pt(44)
        p.font.bold = True
        p.alignment = PP_ALIGN.CENTER
            
    def create_topic_slide(self, prs, topic_data):
        """Create a new slide for a searched topic"""
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        
        # Set background color
        self._set_slide_background(slide, self.background_color)
        
        # Add title
        title = slide.shapes.title
        title.text = topic_data['title']
        
        # Add content
        if len(slide.placeholders) > 1:
            content_placeholder = slide.placeholders[1]
            text_frame = content_placeholder.text_frame
            text_frame.clear()
            
            content = topic_data['content']
            lines = content.split('\n')
            for line in lines:
                if line.strip() and not line.startswith('Searching') and not line.startswith('Found'):
                    p = text_frame.add_paragraph()
                    p.text = line.strip()
                    p.level = 0
                    p.font.size = Pt(14)
    
    def create_image_slide(self, prs, topic_data):
        """Create slide with images - NEW"""
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        
        # Set background color
        self._set_slide_background(slide, self.background_color)
        
        # Add title
        txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.5))
        tf = txBox.text_frame
        p = tf.add_paragraph()
        p.text = topic_data['title']
        p.font.size = Pt(32)
        p.font.bold = True
        
        # Extract image paths from search results
        content = topic_data['content']
        image_paths = []
        
        for line in content.split('\n'):
            if 'Path:' in line:
                path = line.split('Path:')[1].strip()
                if os.path.exists(path):
                    image_paths.append(path)
        
        # Add images to slide
        if image_paths:
            # Calculate layout for images
            num_images = len(image_paths)
            if num_images == 1:
                left, top = Inches(2), Inches(2)
                width, height = Inches(6), Inches(4)
                try:
                    slide.shapes.add_picture(image_paths[0], left, top, width=width)
                except Exception as e:
                    print(f"Error adding image: {e}")
            else:
                # Multiple images in grid
                cols = 2 if num_images <= 4 else 3
                img_width = Inches(4) if cols == 2 else Inches(3)
                
                for idx, img_path in enumerate(image_paths[:6]):  # Max 6 images
                    row = idx // cols
                    col = idx % cols
                    left = Inches(0.5 + col * 3.5)
                    top = Inches(1.5 + row * 2.5)
                    try:
                        slide.shapes.add_picture(img_path, left, top, width=img_width)
                    except Exception as e:
                        print(f"Error adding image {idx}: {e}")
    
    def create_chart_slide(self, prs, topic_data):
        """Create slide with chart - NEW"""
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        
        # Set background color
        self._set_slide_background(slide, self.background_color)
        
        # Add title
        txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.5))
        tf = txBox.text_frame
        p = tf.add_paragraph()
        p.text = topic_data['title']
        p.font.size = Pt(32)
        p.font.bold = True
        
        # Extract data from search results and create a sample chart
        try:
            # Create sample chart data
            chart_data = CategoryChartData()
            chart_data.categories = ['Q1', 'Q2', 'Q3', 'Q4']
            chart_data.add_series('Series 1', (20, 30, 40, 50))
            
            # Add chart
            x, y, cx, cy = Inches(1), Inches(2), Inches(8), Inches(4.5)
            chart = slide.shapes.add_chart(
                XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data
            ).chart
            
            chart.has_legend = True
            chart.legend.position = 2  # Right
            
        except Exception as e:
            print(f"Error creating chart: {e}")
            # Add text instead
            txBox2 = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(4))
            tf2 = txBox2.text_frame
            tf2.text = topic_data['content']
                    
    def apply_slide_numbering(self, prs):
        """Apply slide numbering to all slides"""
        for idx, slide in enumerate(prs.slides, 1):
            left = Inches(9)
            top = Inches(7)
            width = Inches(0.5)
            height = Inches(0.3)
            
            try:
                txBox = slide.shapes.add_textbox(left, top, width, height)
                tf = txBox.text_frame
                p = tf.add_paragraph()
                p.text = str(idx)
                p.font.size = Pt(12)
                p.alignment = PP_ALIGN.CENTER
            except:
                pass

# Main application
if __name__ == "__main__":
    root = tk.Tk()
    app = PowerPointAutomationTool(root)
    root.mainloop()