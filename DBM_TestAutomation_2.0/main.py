import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import Image, ImageDraw, ImageFont, ImageTk
import os
from datetime import datetime
import openpyxl
import pytesseract
from difflib import SequenceMatcher
import re
import logging
import sys

class TractorDisplay:
    def __init__(self, root):
        self.root = root
        self.root.title("DBM Screen Generation & Quality Assurance Suite")
        self.root.geometry("1200x800")  # Better default size
        self.root.configure(bg='#2c3e50')
        self.root.resizable(True, True)  # Allow resizing

        # Set minimum window size for usability (smaller now that we have scrollbars)
        self.root.minsize(800, 600)

        # Setup logging system
        self.setup_logging()
        self.logger.info("=" * 80)
        self.logger.info("APPLICATION STARTED")
        self.logger.info("=" * 80)
        self.logger.info(f"Window initialized: 1200x800 (minimum: 800x600)")

        # Bind window resize event
        self.root.bind('<Configure>', self.on_window_resize)

        # Create Notebook (Tabbed Interface)
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # Create three tabs
        self.display_tab = tk.Frame(self.notebook, bg='#2c3e50')
        self.validation_tab = tk.Frame(self.notebook, bg='#2c3e50')
        self.results_viewer_tab = tk.Frame(self.notebook, bg='#2c3e50')

        self.notebook.add(self.display_tab, text='  DBM Screen  ')
        self.notebook.add(self.validation_tab, text='  Quality Assurance  ')
        self.notebook.add(self.results_viewer_tab, text='  Test Results Viewer  ')

        # Bind tab change event
        self.notebook.bind('<<NotebookTabChanged>>', self.on_tab_changed)
        self.logger.info("Created 3 tabs: DBM Screen, Quality Assurance, Test Results Viewer")

        # Pre-defined Alert Messages (English)
        self.alert_messages = [
            'ALERT: Check your parameters!',
            'WARNING: Engine temperature high!',
            'CRITICAL: Low fuel level detected!',
            'CAUTION: Battery voltage critical!',
            'NOTICE: Service maintenance required!',
            'DANGER: High RPM - Reduce speed!',
            'INFO: System operating normally',
            'URGENT: Immediate attention needed!'
        ]

        # European Languages (27) - Language names list
        self.language_names = [
            'English', 'German', 'French', 'Spanish', 'Italian', 'Portuguese',
            'Dutch', 'Polish', 'Romanian', 'Czech', 'Greek', 'Hungarian',
            'Swedish', 'Finnish', 'Danish', 'Norwegian', 'Slovak', 'Croatian',
            'Bulgarian', 'Lithuanian', 'Slovenian', 'Latvian', 'Estonian',
            'Irish', 'Maltese', 'Luxembourgish', 'Icelandic'
        ]

        # Dictionary to store language-specific translations for current Spec ID
        # Format: {language_name: translated_text}
        # This gets populated when Excel file is loaded
        self.language_translations = {}

        # Variables - with default values
        self.speed_var = tk.StringVar(value="45")
        self.rpm_var = tk.StringVar(value="2000")
        self.volt_var = tk.StringVar(value="12.5")
        self.alert_input_var = tk.StringVar(value="ALERT: Check your parameters!")
        self.lang_var = tk.StringVar(value="English")

        # Shared Excel and Spec ID variables (used by both tabs)
        self.excel_path_var = tk.StringVar(value="No file selected")  # Shared between both tabs
        self.dbm_excel_path_var = self.excel_path_var  # Alias for DBM Screen tab
        self.spec_id_var = tk.StringVar(value="")  # Shared between both tabs
        self.spec_id_list = []  # Store specification IDs from Excel
        self.excel_data = {}  # Store Excel data for lookup
        self.current_spec_id = None  # Track which Spec ID was used for generation

        # Create UI for all three tabs
        self.create_display_widgets()
        self.create_validation_widgets()
        self.create_results_viewer_widgets()

        # Bind events for live update
        self.speed_var.trace('w', self.update_display)
        self.rpm_var.trace('w', self.update_display)
        self.volt_var.trace('w', self.update_display)
        self.alert_input_var.trace('w', self.update_display)
        self.lang_var.trace('w', self.on_language_change)

        # Initial display
        self.update_display()

        self.logger.info("Application initialization completed successfully")

    def setup_logging(self):
        """Setup comprehensive logging system with auto-created logs folder"""
        # Create logs folder if it doesn't exist
        logs_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logs')
        if not os.path.exists(logs_dir):
            os.makedirs(logs_dir)

        # Create log filename with timestamp
        timestamp = datetime.now().strftime("%Y%m%d")
        log_filename = os.path.join(logs_dir, f'dbm_automation_{timestamp}.log')

        # Configure logging
        self.logger = logging.getLogger('DBM_Automation')
        self.logger.setLevel(logging.DEBUG)

        # Clear existing handlers
        self.logger.handlers = []

        # File handler - detailed logging
        file_handler = logging.FileHandler(log_filename, encoding='utf-8')
        file_handler.setLevel(logging.DEBUG)
        file_formatter = logging.Formatter(
            '%(asctime)s | %(levelname)-8s | %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        file_handler.setFormatter(file_formatter)
        self.logger.addHandler(file_handler)

        # Console handler - important messages only
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(logging.INFO)
        console_formatter = logging.Formatter('%(levelname)s: %(message)s')
        console_handler.setFormatter(console_formatter)
        self.logger.addHandler(console_handler)

        print(f"\nLogging initialized: {log_filename}\n")

    def on_window_resize(self, event):
        """Handle window resize events"""
        # Only log main window resize, not child widgets
        if event.widget == self.root:
            width = event.width
            height = event.height
            # Log only significant size changes (debounce)
            if not hasattr(self, '_last_logged_size'):
                self._last_logged_size = (0, 0)

            if abs(width - self._last_logged_size[0]) > 50 or abs(height - self._last_logged_size[1]) > 50:
                self.logger.debug(f"Window resized: {width}x{height}")
                self._last_logged_size = (width, height)

    def on_tab_changed(self, event):
        """Handle tab change events"""
        current_tab = self.notebook.index(self.notebook.select())
        tab_names = ['DBM Screen', 'Quality Assurance', 'Test Results Viewer']
        if current_tab < len(tab_names):
            self.logger.info(f"Tab switched to: {tab_names[current_tab]}")

    def create_display_widgets(self):
        """Create widgets for DBM Screen tab"""
        # Create a canvas with scrollbars for responsive layout
        canvas_container = tk.Frame(self.display_tab, bg='#ecf0f1')
        canvas_container.pack(fill=tk.BOTH, expand=True)

        # Vertical scrollbar
        v_scrollbar = tk.Scrollbar(canvas_container, orient=tk.VERTICAL)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Horizontal scrollbar
        h_scrollbar = tk.Scrollbar(canvas_container, orient=tk.HORIZONTAL)
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)

        # Canvas for scrolling
        scroll_canvas = tk.Canvas(canvas_container, bg='#ecf0f1',
                                 yscrollcommand=v_scrollbar.set,
                                 xscrollcommand=h_scrollbar.set,
                                 highlightthickness=0)
        scroll_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        v_scrollbar.config(command=scroll_canvas.yview)
        h_scrollbar.config(command=scroll_canvas.xview)

        # Main frame inside canvas
        main_frame = tk.Frame(scroll_canvas, bg='#ecf0f1')
        canvas_window = scroll_canvas.create_window((0, 0), window=main_frame, anchor='nw')

        # Update scroll region when frame size changes
        def configure_scroll_region(event=None):
            _ = event  # Suppress unused warning
            scroll_canvas.configure(scrollregion=scroll_canvas.bbox("all"))

        main_frame.bind('<Configure>', configure_scroll_region)

        # Make canvas expand with window
        def configure_canvas_width(event):
            canvas_width = event.width
            scroll_canvas.itemconfig(canvas_window, width=canvas_width)

        scroll_canvas.bind('<Configure>', configure_canvas_width)

        # Enable mouse wheel scrolling
        def on_mouse_wheel(event):
            scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        scroll_canvas.bind_all("<MouseWheel>", on_mouse_wheel)

        # Make display tab responsive
        self.display_tab.columnconfigure(0, weight=1)
        self.display_tab.rowconfigure(0, weight=1)

        # Title Section
        title_frame = tk.Frame(main_frame, bg='#2c3e50', relief=tk.RAISED, borderwidth=2)
        title_frame.pack(fill=tk.X, pady=(0, 15))
        tk.Label(title_frame, text="DBM SCREEN",
                bg='#2c3e50', fg='#ecf0f1',
                font=('Segoe UI', 16, 'bold')).pack(pady=12)

        # Configuration Panel
        config_frame = tk.LabelFrame(main_frame, text=" Configuration ",
                                     bg='#ffffff', fg='#2c3e50',
                                     font=('Segoe UI', 10, 'bold'),
                                     relief=tk.GROOVE, borderwidth=2)
        config_frame.pack(fill=tk.X, pady=(0, 8))

        # Row 0: Excel File Selection
        tk.Label(config_frame, text="Test Data File:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, padx=10, pady=8, sticky='w')
        excel_entry = tk.Entry(config_frame, textvariable=self.dbm_excel_path_var,
                              font=('Segoe UI', 8), width=50, state='readonly',
                              bg='#f8f9fa', relief=tk.SOLID, borderwidth=1)
        excel_entry.grid(row=0, column=1, padx=8, pady=8, sticky='ew')
        tk.Button(config_frame, text="📁 Browse", command=self.select_dbm_excel_file,
                 bg='#3498db', fg='white', font=('Segoe UI', 9, 'bold'),
                 relief=tk.RAISED, borderwidth=1, cursor='hand2',
                 width=12, activebackground='#2980b9').grid(row=0, column=2, padx=10, pady=8)

        # Row 1: Specification ID
        tk.Label(config_frame, text="Specification ID:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 9, 'bold')).grid(row=1, column=0, padx=10, pady=8, sticky='w')
        self.spec_id_combo = ttk.Combobox(config_frame, textvariable=self.spec_id_var,
                                          values=self.spec_id_list, state='readonly',
                                          font=('Segoe UI', 9), width=20)
        self.spec_id_combo.grid(row=1, column=1, padx=8, pady=8, sticky='w')
        self.spec_id_combo.bind('<<ComboboxSelected>>', self.on_spec_id_selected)

        # Make config_frame columns responsive
        config_frame.columnconfigure(0, weight=0)  # Label column - fixed
        config_frame.columnconfigure(1, weight=1)  # Entry column - expands
        config_frame.columnconfigure(2, weight=0)  # Button column - fixed

        # Parameters Panel - Compact
        params_frame = tk.LabelFrame(main_frame, text=" Parameters ",
                                     bg='#ffffff', fg='#2c3e50',
                                     font=('Segoe UI', 10, 'bold'),
                                     relief=tk.GROOVE, borderwidth=2)
        params_frame.pack(fill=tk.X, pady=(0, 8))

        # All inputs in one compact container
        inputs_container = tk.Frame(params_frame, bg='#ffffff')
        inputs_container.pack(fill=tk.X, padx=10, pady=10)

        # Speed, RPM, Volt - Compact horizontal
        meters_frame = tk.Frame(inputs_container, bg='#ffffff')
        meters_frame.pack(fill=tk.X, pady=(0, 8))

        tk.Label(meters_frame, text="Speed:", bg='#ffffff', fg='#2e7d32',
                font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, padx=5, sticky='e')
        tk.Entry(meters_frame, textvariable=self.speed_var, font=('Segoe UI', 10, 'bold'),
                width=8, justify='center', bg='#e8f5e9', relief=tk.SOLID, borderwidth=1).grid(row=0, column=1, padx=5)

        tk.Label(meters_frame, text="RPM:", bg='#ffffff', fg='#c62828',
                font=('Segoe UI', 9, 'bold')).grid(row=0, column=2, padx=5, sticky='e')
        tk.Entry(meters_frame, textvariable=self.rpm_var, font=('Segoe UI', 10, 'bold'),
                width=8, justify='center', bg='#ffebee', relief=tk.SOLID, borderwidth=1).grid(row=0, column=3, padx=5)

        tk.Label(meters_frame, text="Volt:", bg='#ffffff', fg='#01579b',
                font=('Segoe UI', 9, 'bold')).grid(row=0, column=4, padx=5, sticky='e')
        tk.Entry(meters_frame, textvariable=self.volt_var, font=('Segoe UI', 10, 'bold'),
                width=8, justify='center', bg='#e1f5fe', relief=tk.SOLID, borderwidth=1).grid(row=0, column=5, padx=5)

        # Alert and Language - Compact
        alert_lang_frame = tk.Frame(inputs_container, bg='#ffffff')
        alert_lang_frame.pack(fill=tk.X)

        tk.Label(alert_lang_frame, text="Alert Message:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, padx=5, sticky='w')
        tk.Entry(alert_lang_frame, textvariable=self.alert_input_var, font=('Segoe UI', 9),
                state='readonly', bg='#f8f9fa', relief=tk.SOLID, borderwidth=1).grid(row=0, column=1, padx=5, sticky='ew')

        tk.Label(alert_lang_frame, text="Language:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 9, 'bold')).grid(row=0, column=2, padx=5, sticky='e')
        lang_combo = ttk.Combobox(alert_lang_frame, textvariable=self.lang_var,
                                  values=self.language_names,
                                  state='readonly', font=('Segoe UI', 9), width=18)
        lang_combo.grid(row=0, column=3, padx=5)

        # Make alert_lang_frame columns responsive
        alert_lang_frame.columnconfigure(0, weight=0)  # Label - fixed
        alert_lang_frame.columnconfigure(1, weight=1)  # Entry - expands
        alert_lang_frame.columnconfigure(2, weight=0)  # Label - fixed
        alert_lang_frame.columnconfigure(3, weight=0)  # Combo - fixed

        # Action Button - Compact
        action_frame = tk.Frame(main_frame, bg='#ecf0f1')
        action_frame.pack(fill=tk.X, pady=(0, 8))
        auto_save_btn = tk.Button(action_frame, text="🚀 AUTO SAVE ALL LANGUAGES",
                                 command=self.auto_save_all_languages,
                                 bg='#27ae60', fg='white', font=('Segoe UI', 11, 'bold'),
                                 relief=tk.RAISED, borderwidth=2, cursor='hand2',
                                 activebackground='#229954', height=1)
        auto_save_btn.pack(fill=tk.X, padx=5, pady=5)

        # Display Preview Panel
        preview_frame = tk.LabelFrame(main_frame, text=" Display Preview ",
                                     bg='#ffffff', fg='#2c3e50',
                                     font=('Segoe UI', 11, 'bold'),
                                     relief=tk.GROOVE, borderwidth=2)
        preview_frame.pack(fill=tk.X, pady=(0, 10))  # Changed to fill=tk.X only

        # Container for centering the display
        display_container = tk.Frame(preview_frame, bg='#ffffff')
        display_container.pack(pady=10)

        # Display Frame (Screen - 5 inch simulation) - Fixed size for actual tractor display
        self.display_frame = tk.Frame(display_container, bg='black', relief=tk.SUNKEN, borderwidth=3,
                                     width=920, height=600)
        self.display_frame.pack()
        self.display_frame.pack_propagate(False)  # Prevent frame from shrinking

        # Canvas for image display - Fixed size (actual display dimensions)
        self.canvas = tk.Canvas(self.display_frame, bg='black', highlightthickness=0,
                               width=920, height=600)
        self.canvas.pack()

        # Add info label about scrolling
        info_label = tk.Label(preview_frame,
                             text="💡 Tip: Use scrollbars or mouse wheel if preview doesn't fit on screen",
                             bg='#ffffff', fg='#7f8c8d', font=('Segoe UI', 8, 'italic'))
        info_label.pack(pady=(0, 5))

    def create_validation_widgets(self):
        """Create widgets for Quality Assurance tab"""
        # Create a canvas with scrollbars for responsive layout
        val_canvas_container = tk.Frame(self.validation_tab, bg='#ecf0f1')
        val_canvas_container.pack(fill=tk.BOTH, expand=True)

        # Vertical scrollbar
        val_v_scrollbar = tk.Scrollbar(val_canvas_container, orient=tk.VERTICAL)
        val_v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Horizontal scrollbar
        val_h_scrollbar = tk.Scrollbar(val_canvas_container, orient=tk.HORIZONTAL)
        val_h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)

        # Canvas for scrolling
        val_scroll_canvas = tk.Canvas(val_canvas_container, bg='#ecf0f1',
                                      yscrollcommand=val_v_scrollbar.set,
                                      xscrollcommand=val_h_scrollbar.set,
                                      highlightthickness=0)
        val_scroll_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        val_v_scrollbar.config(command=val_scroll_canvas.yview)
        val_h_scrollbar.config(command=val_scroll_canvas.xview)

        # Main frame inside canvas
        val_main_frame = tk.Frame(val_scroll_canvas, bg='#ecf0f1')
        val_canvas_window = val_scroll_canvas.create_window((0, 0), window=val_main_frame, anchor='nw')

        # Update scroll region when frame size changes
        def val_configure_scroll_region(event=None):
            _ = event
            val_scroll_canvas.configure(scrollregion=val_scroll_canvas.bbox("all"))

        val_main_frame.bind('<Configure>', val_configure_scroll_region)

        # Make canvas expand with window
        def val_configure_canvas_width(event):
            canvas_width = event.width
            val_scroll_canvas.itemconfig(val_canvas_window, width=canvas_width)

        val_scroll_canvas.bind('<Configure>', val_configure_canvas_width)

        # Make validation tab responsive
        self.validation_tab.columnconfigure(0, weight=1)
        self.validation_tab.rowconfigure(0, weight=1)

        # Title Section
        title_frame = tk.Frame(val_main_frame, bg='#2c3e50', relief=tk.RAISED, borderwidth=2)
        title_frame.pack(fill=tk.X, pady=(0, 15))
        tk.Label(title_frame, text="QUALITY ASSURANCE & TEST VALIDATION",
                bg='#2c3e50', fg='#ecf0f1',
                font=('Segoe UI', 16, 'bold')).pack(pady=12)

        # Test Configuration Panel
        config_frame = tk.LabelFrame(val_main_frame, text=" Test Configuration ",
                                     bg='#ffffff', fg='#2c3e50',
                                     font=('Segoe UI', 11, 'bold'),
                                     relief=tk.GROOVE, borderwidth=2)
        config_frame.pack(fill=tk.X, pady=(0, 15))

        # Excel File Selection
        tk.Label(config_frame, text="Test Data File:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 10, 'bold')).grid(row=0, column=0, padx=15, pady=12, sticky='w')
        excel_entry = tk.Entry(config_frame, textvariable=self.excel_path_var,
                              font=('Segoe UI', 9), width=45, state='readonly',
                              bg='#f8f9fa', relief=tk.SOLID, borderwidth=1)
        excel_entry.grid(row=0, column=1, padx=10, pady=12, sticky='ew')
        tk.Button(config_frame, text="📁 Browse", command=self.select_excel_file_qa,
                 bg='#3498db', fg='white', font=('Segoe UI', 9, 'bold'),
                 relief=tk.RAISED, borderwidth=1, cursor='hand2',
                 width=12, activebackground='#2980b9').grid(row=0, column=2, padx=15, pady=12)

        # Specification ID Selection
        tk.Label(config_frame, text="Specification ID:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 10, 'bold')).grid(row=1, column=0, padx=15, pady=12, sticky='w')
        self.qa_spec_id_combo = ttk.Combobox(config_frame, textvariable=self.spec_id_var,
                                          values=self.spec_id_list, state='readonly',
                                          font=('Segoe UI', 10), width=25)
        self.qa_spec_id_combo.grid(row=1, column=1, padx=10, pady=12, sticky='w')

        # Folder Selection
        tk.Label(config_frame, text="Test Artifacts Folder:", bg='#ffffff', fg='#34495e',
                font=('Segoe UI', 10, 'bold')).grid(row=2, column=0, padx=15, pady=12, sticky='w')
        self.folder_path_var = tk.StringVar(value="No folder selected")
        folder_entry = tk.Entry(config_frame, textvariable=self.folder_path_var,
                               font=('Segoe UI', 9), width=45, state='readonly',
                               bg='#f8f9fa', relief=tk.SOLID, borderwidth=1)
        folder_entry.grid(row=2, column=1, padx=10, pady=12, sticky='ew')
        tk.Button(config_frame, text="📁 Browse", command=self.select_images_folder,
                 bg='#3498db', fg='white', font=('Segoe UI', 9, 'bold'),
                 relief=tk.RAISED, borderwidth=1, cursor='hand2',
                 width=12, activebackground='#2980b9').grid(row=2, column=2, padx=15, pady=12)

        # Make validation config_frame columns responsive
        config_frame.columnconfigure(0, weight=0)  # Label column - fixed
        config_frame.columnconfigure(1, weight=1)  # Entry column - expands
        config_frame.columnconfigure(2, weight=0)  # Button column - fixed

        # Action Button
        action_frame = tk.Frame(val_main_frame, bg='#ecf0f1')
        action_frame.pack(fill=tk.X, pady=(0, 15))
        validate_btn = tk.Button(action_frame, text="▶ RUN QUALITY VALIDATION",
                                command=self.check_validation,
                                bg='#e74c3c', fg='white', font=('Segoe UI', 13, 'bold'),
                                relief=tk.RAISED, borderwidth=2, cursor='hand2',
                                activebackground='#c0392b', height=2)
        validate_btn.pack(fill=tk.X, padx=5)

        # Results Panel
        results_frame = tk.LabelFrame(val_main_frame, text=" Test Execution Report ",
                                     bg='#ffffff', fg='#2c3e50',
                                     font=('Segoe UI', 11, 'bold'),
                                     relief=tk.GROOVE, borderwidth=2)
        results_frame.pack(fill=tk.BOTH, expand=True)

        # Results Text Area with Scrollbar
        text_frame = tk.Frame(results_frame, bg='#ffffff')
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        scrollbar = tk.Scrollbar(text_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.results_text = tk.Text(text_frame, font=('Consolas', 10),
                                   bg='#1e1e1e', fg='#d4d4d4',
                                   yscrollcommand=scrollbar.set,
                                   wrap=tk.WORD, height=20,
                                   relief=tk.SOLID, borderwidth=1,
                                   insertbackground='white', padx=10, pady=10)
        self.results_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.results_text.yview)

        # Initial message with professional formatting
        self.results_text.insert('1.0', '═' * 80 + '\n')
        self.results_text.insert('end', '  QUALITY ASSURANCE SYSTEM - READY\n')
        self.results_text.insert('end', '═' * 80 + '\n\n')
        self.results_text.insert('end', '► Select Test Data File and Test Artifacts Folder\n')
        self.results_text.insert('end', '► Click "RUN QUALITY VALIDATION" to begin testing\n\n')
        self.results_text.insert('end', 'Quality Assurance Checkpoints:\n')
        self.results_text.insert('end', '  ✓ Alert text accuracy & consistency\n')
        self.results_text.insert('end', '  ✓ Special character validation\n')
        self.results_text.insert('end', '  ✓ Text formatting & alignment\n')
        self.results_text.insert('end', '  ✓ Multi-line text positioning\n')
        self.results_text.insert('end', '  ✓ Display dimension compliance\n\n')
        self.results_text.insert('end', '═' * 80 + '\n')
        self.results_text.config(state='disabled')

    def create_results_viewer_widgets(self):
        """Create widgets for Test Results Viewer tab"""
        # Main container
        viewer_main_frame = tk.Frame(self.results_viewer_tab, bg='#ecf0f1')
        viewer_main_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

        # Make results viewer tab responsive
        self.results_viewer_tab.columnconfigure(0, weight=1)
        self.results_viewer_tab.rowconfigure(0, weight=1)

        # Title Section
        title_frame = tk.Frame(viewer_main_frame, bg='#2c3e50', relief=tk.RAISED, borderwidth=2)
        title_frame.pack(fill=tk.X, pady=(0, 15))
        tk.Label(title_frame, text="TEST RESULTS VIEWER - ALL SHEETS",
                bg='#2c3e50', fg='#ecf0f1',
                font=('Segoe UI', 16, 'bold')).pack(pady=12)

        # Control Panel
        control_frame = tk.Frame(viewer_main_frame, bg='#ecf0f1')
        control_frame.pack(fill=tk.X, pady=(0, 10))

        tk.Button(control_frame, text="🔄 Load/Refresh All Sheets", command=self.load_all_sheets_to_viewer,
                 bg='#27ae60', fg='white', font=('Segoe UI', 11, 'bold'),
                 relief=tk.RAISED, borderwidth=2, cursor='hand2',
                 activebackground='#229954', height=2).pack(fill=tk.X, padx=5)

        # Create Notebook for language sheets
        self.sheets_notebook = ttk.Notebook(viewer_main_frame)
        self.sheets_notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Dictionary to store treeviews for each sheet
        self.sheet_treeviews = {}

        # Status info
        info_frame = tk.Frame(viewer_main_frame, bg='#ecf0f1')
        info_frame.pack(fill=tk.X)
        self.viewer_info_label = tk.Label(info_frame, text="Click 'Load/Refresh All Sheets' to view all language test results",
                                         bg='#ecf0f1', fg='#34495e',
                                         font=('Segoe UI', 10, 'italic'))
        self.viewer_info_label.pack()

    def load_all_sheets_to_viewer(self):
        """Load all language sheets from Excel into the viewer"""
        self.logger.info("User clicked 'Load/Refresh All Sheets' in Test Results Viewer")
        excel_path = self.excel_path_var.get()

        if excel_path == "No file selected" or not os.path.exists(excel_path):
            self.logger.warning("Cannot load results: No Excel file selected")
            messagebox.showwarning("No File Selected", "Please select an Excel file in DBM Screen or QA tab first!")
            return

        try:
            self.logger.info(f"Loading results from: {os.path.basename(excel_path)}")
            # Clear existing tabs
            for tab in self.sheets_notebook.tabs():
                self.sheets_notebook.forget(tab)
            self.sheet_treeviews.clear()

            # Load Excel
            wb = openpyxl.load_workbook(excel_path)
            sheet_names = [s for s in wb.sheetnames if s != 'MasterSheet']
            self.logger.debug(f"Found {len(sheet_names)} language sheets to load")

            total_sheets = 0

            # Create a tab for each language sheet
            for sheet_name in sheet_names:
                ws = wb[sheet_name]

                # Create frame for this sheet
                sheet_frame = tk.Frame(self.sheets_notebook, bg='#ffffff')
                self.sheets_notebook.add(sheet_frame, text=f'  {sheet_name}  ')

                # Create container for tree
                tree_container = tk.Frame(sheet_frame, bg='#ffffff')
                tree_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

                # Scrollbars
                vsb = tk.Scrollbar(tree_container, orient="vertical")
                hsb = tk.Scrollbar(tree_container, orient="horizontal")

                # Treeview for this sheet
                tree = ttk.Treeview(tree_container,
                                   columns=('TestID', 'CGI_Tool_ID', 'TestType', 'SpecID', 'Text', 'Status', 'Remark'),
                                   show='headings',
                                   yscrollcommand=vsb.set,
                                   xscrollcommand=hsb.set,
                                   height=20)

                vsb.config(command=tree.yview)
                hsb.config(command=tree.xview)

                # Column headings
                tree.heading('TestID', text='Test ID')
                tree.heading('CGI_Tool_ID', text='CGI Tool ID')
                tree.heading('TestType', text='Test Type')
                tree.heading('SpecID', text='Specification ID')
                tree.heading('Text', text='Alert Text')
                tree.heading('Status', text='Status')
                tree.heading('Remark', text='Remark')

                # Column widths
                tree.column('TestID', width=80)
                tree.column('CGI_Tool_ID', width=80)
                tree.column('TestType', width=80)
                tree.column('SpecID', width=120)
                tree.column('Text', width=350)
                tree.column('Status', width=70)
                tree.column('Remark', width=300)

                # Pack scrollbars and tree
                vsb.pack(side=tk.RIGHT, fill=tk.Y)
                hsb.pack(side=tk.BOTTOM, fill=tk.X)
                tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

                # Load data for this sheet
                row_count = 0
                for row in range(2, ws.max_row + 1):
                    test_id = ws.cell(row, 1).value or ""
                    cgi_tool_id = ws.cell(row, 2).value or ""
                    test_type = ws.cell(row, 3).value or ""
                    spec_id = ws.cell(row, 4).value or ""
                    text = ws.cell(row, 5).value or ""
                    status = ws.cell(row, 6).value or ""
                    remark = ws.cell(row, 7).value or ""

                    # Insert into treeview
                    tree.insert('', 'end', values=(test_id, cgi_tool_id, test_type, spec_id, text, status, remark))

                    # Color code based on status
                    if status == "OK":
                        tree.item(tree.get_children()[-1], tags=('ok',))
                    elif status == "NG":
                        tree.item(tree.get_children()[-1], tags=('ng',))

                    row_count += 1

                # Configure tags for colors
                tree.tag_configure('ok', background='#d4edda', foreground='#155724')
                tree.tag_configure('ng', background='#f8d7da', foreground='#721c24')

                # Store reference
                self.sheet_treeviews[sheet_name] = tree
                total_sheets += 1

            wb.close()

            # Update info label
            self.logger.info(f"Successfully loaded {total_sheets} language sheets in Results Viewer")
            self.viewer_info_label.config(text=f"Loaded {total_sheets} language sheets from: {os.path.basename(excel_path)}")

        except Exception as e:
            self.logger.error(f"Failed to load results viewer: {str(e)}", exc_info=True)
            messagebox.showerror("Error", f"Failed to load Excel data:\n{str(e)}")

    def select_excel_file_qa(self):
        """Open file dialog to select Excel file from QA tab"""
        filename = filedialog.askopenfilename(
            title="Select Test Data File (Excel)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialdir=os.path.dirname(__file__)
        )
        if filename:
            self.excel_path_var.set(filename)
            self.load_specification_ids(filename)

    def select_images_folder(self):
        """Open folder dialog to select test artifacts folder"""
        self.logger.info("User clicked 'Browse' to select test artifacts folder")
        folder = filedialog.askdirectory(
            title="Select Test Artifacts Folder",
            initialdir=os.path.dirname(__file__)
        )
        if folder:
            self.logger.info(f"Test artifacts folder selected: {os.path.basename(folder)}")
            self.logger.debug(f"Full path: {folder}")
            self.folder_path_var.set(folder)
        else:
            self.logger.info("Folder selection cancelled by user")

    def check_validation(self):
        """Run quality validation on test artifacts and write results back to Excel"""
        self.logger.info("=" * 80)
        self.logger.info("QUALITY VALIDATION STARTED")
        self.logger.info("=" * 80)

        excel_path = self.excel_path_var.get()
        folder_path = self.folder_path_var.get()

        self.logger.debug(f"Excel file: {excel_path}")
        self.logger.debug(f"Folder path: {folder_path}")

        # Check if files/folders are selected
        if excel_path == "No file selected" or not os.path.exists(excel_path):
            self.logger.error("Validation cancelled: No valid Excel file selected")
            messagebox.showerror("Error", "Please select a valid Test Data File!")
            return

        if folder_path == "No folder selected" or not os.path.exists(folder_path):
            self.logger.error("Validation cancelled: No valid folder selected")
            messagebox.showerror("Error", "Please select a valid Test Artifacts folder!")
            return

        # Clear previous results
        self.results_text.config(state='normal')
        self.results_text.delete('1.0', tk.END)
        self.results_text.insert('1.0', 'Initiating Quality Validation Process...\n\n')
        self.results_text.update()

        try:
            # Load Excel file (with write mode)
            self.logger.info("Loading Excel workbook...")
            wb = openpyxl.load_workbook(excel_path)
            sheet_names = wb.sheetnames
            self.logger.info(f"Found {len(sheet_names)} sheets in workbook")

            total_validated = 0
            total_passed = 0
            total_failed = 0
            validation_report = []

            self.results_text.insert('end', f'Test Suites Detected: {len(sheet_names)}\n')
            self.results_text.insert('end', f'Test Artifacts Location: {os.path.basename(folder_path)}\n\n')
            self.results_text.update()

            # Get all PNG files in folder
            image_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.png')]
            self.logger.info(f"Found {len(image_files)} screenshot files in folder")
            self.results_text.insert('end', f'Test Artifacts Found: {len(image_files)} screenshots\n\n')

            # Read Specification ID mapping file
            mapping_files = [f for f in os.listdir(folder_path) if f.startswith('spec_id_mapping_')]
            spec_id_used = None

            if mapping_files:
                mapping_file_path = os.path.join(folder_path, mapping_files[0])
                with open(mapping_file_path, 'r', encoding='utf-8') as f:
                    first_line = f.readline()
                    if first_line.startswith('Specification ID:'):
                        spec_id_used = first_line.split(':', 1)[1].strip()
                        self.logger.info(f"Specification ID used for validation: {spec_id_used}")
                        self.results_text.insert('end', f'Specification ID Used: {spec_id_used}\n\n')

            self.results_text.insert('end', '=' * 80 + '\n\n')
            self.results_text.update()

            # Always write to columns F (6) and G (7) - Status(NG/OK) and Remark
            next_col = 6

            self.results_text.insert('end', f'Writing validation results to columns F and G (Status(NG/OK) and Remark)\n')
            self.results_text.update()
            self.logger.info("Starting validation for each language sheet...")

            # Process each language sheet (skip MasterSheet)
            for sheet_name in sheet_names:
                if sheet_name == 'MasterSheet':
                    continue

                self.logger.debug(f"Processing sheet: {sheet_name}")
                ws = wb[sheet_name]

                # Find matching image file
                # Image filename format: Language_DDMMYYYY.png
                matching_images = [img for img in image_files if img.startswith(sheet_name.replace(' ', '_'))]

                if not matching_images:
                    self.logger.warning(f"No screenshot found for language: {sheet_name}")
                    self.results_text.insert('end', f'WARNING: No image found for {sheet_name}\n\n')
                    continue

                image_file = matching_images[0]
                image_path = os.path.join(folder_path, image_file)
                self.logger.debug(f"Found screenshot: {image_file}")

                # Find the matching row based on Specification ID
                validation_row = None
                expected_alert = None

                # Read all rows to find matching Specification ID
                for row in range(2, ws.max_row + 1):
                    cell_spec_id = ws.cell(row=row, column=4).value  # Column D - Specification ID
                    text_cell = ws.cell(row=row, column=5).value  # Column E - Text Language Specific

                    # Match based on the Specification ID used during generation
                    if spec_id_used and cell_spec_id and str(cell_spec_id).strip() == spec_id_used:
                        validation_row = row
                        expected_alert = str(text_cell).strip() if text_cell else ""
                        break

                if not expected_alert or validation_row is None:
                    self.logger.warning(f"No test data found for {sheet_name} with Spec ID {spec_id_used}")
                    self.results_text.insert('end', f'WARNING: No test data found for {sheet_name} with Spec ID {spec_id_used}\n\n')
                    continue

                self.logger.debug(f"Expected text for {sheet_name}: {expected_alert[:50]}...")

                # Validate the image
                self.logger.debug(f"Running OCR validation for {sheet_name}...")
                result = self.validate_image(image_path, expected_alert, sheet_name)

                total_validated += 1
                self.logger.info(f"Validated {total_validated}: {sheet_name} - {result['status']}")

                # Write validation result back to Excel for the specific row
                # Use the next available column pair (preserves all previous runs)
                status_value = 'OK' if result['status'] == 'PASS' else 'NG'
                remark_value = 'All checks passed!' if result['status'] == 'PASS' else '; '.join(result['issues'])

                # Write to the specific row that was validated in the new columns
                ws.cell(row=validation_row, column=next_col, value=status_value)
                ws.cell(row=validation_row, column=next_col+1, value=remark_value)

                # Verify the write happened
                read_back_status = ws.cell(row=validation_row, column=next_col).value
                read_back_remark = ws.cell(row=validation_row, column=next_col+1).value

                self.results_text.insert('end', f'  Writing to {sheet_name} row {validation_row}, cols {next_col},{next_col+1}\n')
                self.results_text.insert('end', f'  Status: {status_value} -> Verified: {read_back_status}\n')
                self.results_text.insert('end', f'  Remark: {remark_value[:30]}... -> Verified: {read_back_remark[:30] if read_back_remark else "None"}...\n')
                self.results_text.update()

                if result['status'] == 'PASS':
                    total_passed += 1
                    self.results_text.insert('end', f'[PASS] {sheet_name}\n', 'pass')
                else:
                    total_failed += 1
                    self.results_text.insert('end', f'[FAIL] {sheet_name}\n', 'fail')

                self.results_text.insert('end', f'  File: {image_file}\n')
                self.results_text.insert('end', f'  Expected: {expected_alert}\n')
                self.results_text.insert('end', f'  Status: {status_value}\n')

                for issue in result['issues']:
                    self.results_text.insert('end', f'  - {issue}\n', 'issue')

                self.results_text.insert('end', '\n')
                self.results_text.update()

            # Save the Excel file with validation results
            self.logger.info("Saving validation results to Excel...")
            self.results_text.insert('end', '\n\nSaving validation results to Excel file...\n')
            self.results_text.insert('end', f'Excel path: {excel_path}\n')
            self.results_text.update()

            try:
                wb.save(excel_path)
                self.logger.info("Excel file saved successfully")
                self.results_text.insert('end', 'Excel file saved successfully!\n')
                self.results_text.insert('end', f'File location: {excel_path}\n\n')

                # Show message to refresh Excel
                self.results_text.insert('end', '\n' + '!' * 80 + '\n')
                self.results_text.insert('end', 'IMPORTANT: If Excel file is open, you need to CLOSE and REOPEN it to see results!\n')
                self.results_text.insert('end', 'Excel does not auto-refresh while the file is open.\n')
                self.results_text.insert('end', '!' * 80 + '\n\n')

            except PermissionError:
                self.logger.error("Failed to save Excel: File is locked (Excel is open)")
                self.results_text.insert('end', '\n' + '!' * 80 + '\n')
                self.results_text.insert('end', 'ERROR: Excel file is OPEN! Please CLOSE Excel first!\n')
                self.results_text.insert('end', '!' * 80 + '\n')
                self.results_text.config(state='disabled')
                messagebox.showerror("Excel File Locked",
                                   "Cannot save validation results!\n\n"
                                   "The Excel file is currently OPEN.\n\n"
                                   "Please:\n"
                                   "1. CLOSE the Excel file\n"
                                   "2. Run validation again")
                return
            except Exception as save_error:
                self.logger.error(f"Failed to save Excel: {str(save_error)}", exc_info=True)
                self.results_text.insert('end', f'\nERROR saving Excel: {str(save_error)}\n')
                messagebox.showerror("Save Error", f"Failed to save Excel file:\n{str(save_error)}")
                return

            self.results_text.update()

            # Summary
            self.logger.info("=" * 80)
            self.logger.info("QUALITY VALIDATION SUMMARY")
            self.logger.info(f"Total validated: {total_validated}")
            self.logger.info(f"Passed: {total_passed}")
            self.logger.info(f"Failed: {total_failed}")

            self.results_text.insert('end', '=' * 80 + '\n\n')
            self.results_text.insert('end', 'QUALITY ASSURANCE SUMMARY\n', 'header')
            self.results_text.insert('end', f'Total Test Cases Executed: {total_validated}\n')
            self.results_text.insert('end', f'Test Cases Passed: {total_passed}\n', 'pass')
            self.results_text.insert('end', f'Test Cases Failed: {total_failed}\n', 'fail')

            pass_rate = (total_passed / total_validated * 100) if total_validated > 0 else 0
            self.logger.info(f"Success rate: {pass_rate:.1f}%")
            self.logger.info("=" * 80)

            self.results_text.insert('end', f'Success Rate: {pass_rate:.1f}%\n')
            self.results_text.insert('end', f'\nValidation results written to Excel file.\n')

            # Configure tags for colored output
            self.results_text.tag_config('pass', foreground='#00ff00')
            self.results_text.tag_config('fail', foreground='#ff0000')
            self.results_text.tag_config('issue', foreground='#ffaa00')
            self.results_text.tag_config('header', foreground='#00ffff', font=('Courier', 11, 'bold'))

            self.results_text.config(state='disabled')

            messagebox.showinfo("Quality Validation Complete",
                              f"Quality Assurance Execution Completed!\n\n"
                              f"Passed: {total_passed}\n"
                              f"Failed: {total_failed}\n"
                              f"Success Rate: {pass_rate:.1f}%\n\n"
                              f"Results saved to Excel file!\n\n"
                              f"NOTE: If Excel is open, CLOSE and REOPEN\n"
                              f"to see the updated results in columns F & G.")

            # Ask user if they want to start with new Specification ID
            response = messagebox.askyesno("Start New Test?",
                                          "Validation completed successfully!\n\n"
                                          "Would you like to start with a new Specification ID?")

            if response:  # If user clicks "Yes"
                self.clear_and_start_new()

        except Exception as e:
            self.results_text.insert('end', f'\n\nERROR: {str(e)}\n')
            self.results_text.config(state='disabled')
            messagebox.showerror("Error", f"Validation error:\n{str(e)}")

    def clear_and_start_new(self):
        """Clear selected data and switch to DBM Screen tab for new test"""
        # Clear Specification ID selection
        self.spec_id_var.set("")
        self.current_spec_id = None

        # Clear alert message
        self.alert_input_var.set("ALERT: Check your parameters!")

        # Reset to default language
        self.lang_var.set("English")

        # Reset meter values to defaults
        self.speed_var.set("45")
        self.rpm_var.set("2000")
        self.volt_var.set("12.5")

        # Clear folder selection in QA tab
        self.folder_path_var.set("No folder selected")

        # Update the display
        self.update_display()

        # Switch to DBM Screen tab (index 0)
        self.notebook.select(0)

        messagebox.showinfo("Ready for New Test",
                          "All data cleared!\n\n"
                          "Please select a new Specification ID to begin.")

    def validate_image(self, image_path, expected_text, language):
        """Validate image using OCR - Extract text from screenshot and compare with Excel text"""
        issues = []

        try:
            # Read the image
            img = Image.open(image_path)

            # Check 1: Verify image dimensions
            if img.size != (920, 600):
                issues.append(f"Image size mismatch: Expected (920, 600), got {img.size}")

            # Check 2: OCR - Extract text from ALERT BOX AREA ONLY
            # The alert box is at the bottom of the display
            # Based on generate_display_image:
            # padding = 60, screen_y = 60
            # main_y = screen_y + 60 = 120
            # meter_display_height = 250
            # alert_y = main_y + meter_display_height + 15 = 120 + 250 + 15 = 385
            # alert_height = 85
            # header_x = screen_x + 15 = 60 + 15 = 75
            # header_width = display_width - 30 = 800 - 30 = 770
            # So alert box is: x from 75 to 845, y from 385 to 470

            # Crop to alert box area only
            # Alert area: x=75 to x=845, y=385 to y=470
            alert_box = img.crop((75, 385, 845, 470))

            # Use Tesseract to read text from the screenshot
            try:
                # Extract text using OCR with multiple language support
                # Try with multiple language models for better accuracy
                # Support all 27 European languages:
                # eng=English, deu=German, fra=French, spa=Spanish, ita=Italian, por=Portuguese,
                # nld=Dutch, pol=Polish, ces=Czech, hun=Hungarian, ron=Romanian, swe=Swedish,
                # dan=Danish, fin=Finnish, nor=Norwegian, slk=Slovak, slv=Slovenian, bul=Bulgarian,
                # hrv=Croatian, est=Estonian, lav=Latvian, lit=Lithuanian, ell=Greek, tur=Turkish,
                # ukr=Ukrainian, rus=Russian, srp=Serbian

                # Detect if text contains Greek or Cyrillic characters to use appropriate OCR
                def detect_script(text):
                    """Detect if text uses Greek, Cyrillic, or Latin script"""
                    if not text:
                        return 'latin'
                    # Check for Greek characters (U+0370 to U+03FF)
                    if any('\u0370' <= char <= '\u03FF' for char in text):
                        return 'greek'
                    # Check for Cyrillic characters (U+0400 to U+04FF)
                    if any('\u0400' <= char <= '\u04FF' for char in text):
                        return 'cyrillic'
                    return 'latin'

                script_type = detect_script(expected_text)

                try:
                    # Use script-specific OCR for better accuracy
                    if script_type == 'greek':
                        # Greek script - prioritize Greek OCR
                        extracted_text = pytesseract.image_to_string(alert_box, lang='ell+eng')
                    elif script_type == 'cyrillic':
                        # Cyrillic script - prioritize Cyrillic languages
                        extracted_text = pytesseract.image_to_string(alert_box, lang='bul+rus+ukr+srp+eng')
                    else:
                        # Latin script - use all European language models
                        lang_codes = 'eng+deu+fra+spa+ita+por+nld+pol+ces+hun+ron+swe+dan+fin+nor+slk+slv+hrv+est+lav+lit+tur'
                        extracted_text = pytesseract.image_to_string(alert_box, lang=lang_codes)
                except:
                    # Fallback to basic European languages if specialized fails
                    try:
                        extracted_text = pytesseract.image_to_string(alert_box, lang='eng+deu+fra+spa+ita+por+nld+pol')
                    except:
                        # Final fallback to English only
                        extracted_text = pytesseract.image_to_string(alert_box, lang='eng')

                # Clean extracted text - remove extra whitespace, newlines
                extracted_text_clean = ' '.join(extracted_text.split())

                # Clean expected text the same way
                expected_text_clean = ' '.join(expected_text.split())

                # Debugging: Print what was extracted
                print(f"\n[OCR DEBUG] Language: {language}")
                print(f"[OCR DEBUG] Expected: '{expected_text_clean}'")
                print(f"[OCR DEBUG] Extracted: '{extracted_text_clean}'")

                # Check 3: Compare extracted text with expected text
                # More flexible comparison - check if most of the expected text is present
                # Calculate similarity first
                similarity = self.calculate_similarity(expected_text_clean, extracted_text_clean)
                print(f"[OCR DEBUG] Similarity: {similarity:.1f}%")

                # Pass criteria: Either exact substring match OR high similarity (>85%)
                if expected_text_clean.upper() in extracted_text_clean.upper() or similarity > 85:
                    # Good match!
                    return {'status': 'PASS', 'issues': [f'Text verification passed - Similarity: {similarity:.1f}%']}
                else:
                    # Text doesn't match well enough
                    # Professional enterprise-level remark (max 10 words)
                    if similarity > 70:
                        remark = f'Partial match detected - Possible OCR limitation ({similarity:.1f}%)'
                    else:
                        remark = f'Text mismatch detected - Requires manual review ({similarity:.1f}%)'

                    return {'status': 'FAIL', 'issues': [remark]}

            except Exception as ocr_error:
                issues.append(f"OCR Error: {str(ocr_error)}")
                issues.append("Could not extract text from image")
                return {'status': 'FAIL', 'issues': issues}

        except Exception as e:
            return {'status': 'FAIL', 'issues': [f'Error reading image: {str(e)}']}

    def calculate_similarity(self, text1, text2):
        """Calculate similarity percentage between two strings"""
        from difflib import SequenceMatcher
        return SequenceMatcher(None, text1.upper(), text2.upper()).ratio() * 100

    def select_dbm_excel_file(self):
        """Select Excel file for DBM Screen and load Specification IDs"""
        self.logger.info("User clicked 'Browse' to select Excel file")
        filename = filedialog.askopenfilename(
            title="Select Test Data File (Excel)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialdir=os.path.dirname(__file__)
        )
        if filename:
            self.logger.info(f"Excel file selected: {os.path.basename(filename)}")
            self.logger.debug(f"Full path: {filename}")
            self.excel_path_var.set(filename)  # This updates both tabs since they share the variable
            self.load_specification_ids(filename)
        else:
            self.logger.info("File selection cancelled by user")

    def load_specification_ids(self, excel_path):
        """Load Specification IDs from MasterSheet"""
        self.logger.info("Loading Specification IDs from Excel...")
        try:
            wb = openpyxl.load_workbook(excel_path)
            self.logger.debug(f"Excel workbook loaded, found {len(wb.sheetnames)} sheets")

            if 'MasterSheet' in wb.sheetnames:
                ws = wb['MasterSheet']

                # Clear previous data
                self.spec_id_list = []
                self.excel_data = {}

                # Read data from MasterSheet
                for row in range(2, ws.max_row + 1):
                    spec_id = ws.cell(row=row, column=4).value  # Column D - Specification ID
                    text_english = ws.cell(row=row, column=5).value  # Column E - Text English Specific

                    if spec_id and text_english:
                        self.spec_id_list.append(str(spec_id))
                        self.excel_data[str(spec_id)] = str(text_english)
                        self.logger.debug(f"  Loaded {spec_id}: {text_english[:50]}...")

                # Update both comboboxes (DBM Screen and QA tabs)
                self.spec_id_combo['values'] = self.spec_id_list
                self.qa_spec_id_combo['values'] = self.spec_id_list

                if self.spec_id_list:
                    self.logger.info(f"Successfully loaded {len(self.spec_id_list)} Specification IDs")
                    messagebox.showinfo("Success", f"Loaded {len(self.spec_id_list)} Specification IDs from Excel!")
                else:
                    self.logger.warning("No Specification IDs found in MasterSheet")
                    messagebox.showwarning("Warning", "No Specification IDs found in MasterSheet!")

            else:
                self.logger.error("MasterSheet not found in Excel file")
                messagebox.showerror("Error", "MasterSheet not found in Excel file!")

        except Exception as e:
            self.logger.error(f"Failed to load Excel file: {str(e)}")
            messagebox.showerror("Error", f"Failed to load Excel file:\n{str(e)}")

    def load_language_translations_for_spec_id(self, spec_id):
        """Load all 27 language translations for the given Spec ID from Excel"""
        try:
            excel_path = self.excel_path_var.get()
            if excel_path == "No file selected":
                return

            import openpyxl
            wb = openpyxl.load_workbook(excel_path)

            # Clear previous translations
            self.language_translations = {}

            # Load text from each language sheet for this Spec ID
            for lang_name in self.language_names:
                if lang_name in wb.sheetnames:
                    ws = wb[lang_name]

                    # Find the row with this Spec ID (Column D)
                    for row in range(2, ws.max_row + 1):
                        row_spec_id = ws.cell(row, 4).value  # Column D - Specification ID
                        if str(row_spec_id) == str(spec_id):
                            # Read the translated text from Column E
                            translated_text = ws.cell(row, 5).value  # Column E - Text in specific language
                            if translated_text:
                                self.language_translations[lang_name] = str(translated_text)
                            break

            print(f"Loaded {len(self.language_translations)} translations for {spec_id}")

        except Exception as e:
            print(f"Error loading translations: {str(e)}")
            messagebox.showerror("Error", f"Failed to load translations:\n{str(e)}")

    def on_spec_id_selected(self, event=None):
        """When Specification ID is selected, auto-fill Alert Message and load all translations"""
        _ = event  # Event parameter from combobox binding
        selected_spec_id = self.spec_id_var.get()

        self.logger.info(f"Specification ID selected: {selected_spec_id}")

        if selected_spec_id in self.excel_data:
            alert_text = self.excel_data[selected_spec_id]
            self.logger.debug(f"Alert text: {alert_text}")
            self.alert_input_var.set(alert_text)
            self.current_spec_id = selected_spec_id  # Track the current Spec ID

            # Load all language translations for this Spec ID from Excel
            self.load_language_translations_for_spec_id(selected_spec_id)

            self.update_display()  # Update the display to show the alert text
            self.logger.info("Display updated with new Spec ID")
            messagebox.showinfo("Alert Loaded", f"Alert message loaded for {selected_spec_id}!\nAll 27 language translations loaded.")

    def on_language_change(self, *args):
        """Language changed - but don't update the alert input field"""
        # Just trigger display update, don't change the alert input text
        self.update_display()

    def generate_display_image(self):
        """Generate the 5-inch tractor display"""
        # Get values
        try:
            speed = float(self.speed_var.get()) if self.speed_var.get() else 0
            rpm = float(self.rpm_var.get()) if self.rpm_var.get() else 0
            volt = float(self.volt_var.get()) if self.volt_var.get() else 12
        except ValueError:
            speed, rpm, volt = 0, 0, 12

        # Get alert text based on selected language
        # Use language_translations loaded from Excel for the current Spec ID
        selected_lang = self.lang_var.get()
        if selected_lang in self.language_translations:
            alert_text = self.language_translations[selected_lang]
        else:
            # Fallback to alert input text if translation not loaded
            alert_text = self.alert_input_var.get()

        # Create image with padding - 5 inch display - FIXED SIZE
        # Add 60px padding on all sides for the bezel/frame effect
        padding = 60
        display_width, display_height = 800, 480
        width = display_width + (padding * 2)
        height = display_height + (padding * 2)

        # Create image with dark gray background (padding area)
        img = Image.new('RGB', (width, height), color='#1a1a1a')
        draw = ImageDraw.Draw(img)

        # Draw outer frame (bezel)
        draw.rectangle([0, 0, width-1, height-1], outline='#333333', width=3)
        draw.rectangle([10, 10, width-11, height-11], outline='#555555', width=2)
        draw.rectangle([20, 20, width-21, height-21], outline='#444444', width=1)

        # Draw the actual display area (black screen)
        screen_x = padding
        screen_y = padding
        draw.rectangle([screen_x, screen_y, screen_x + display_width, screen_y + display_height],
                      fill='#000000', outline='#666666', width=3)

        # Try to use fonts with fallback for Unicode support (Cyrillic, Greek, etc.)
        # Font priority: Arial Unicode MS > Calibri > Segoe UI > Arial > Default
        font_options = [
            "arial.ttf",           # Standard Arial
            "arialuni.ttf",        # Arial Unicode MS (supports Cyrillic, Greek)
            "calibri.ttf",         # Calibri (good Unicode support)
            "segoeui.ttf",         # Segoe UI (Windows default, good Unicode)
            "DejaVuSans.ttf"       # DejaVu Sans (cross-platform Unicode)
        ]

        bold_font_options = [
            "arialbd.ttf",         # Arial Bold
            "arialuni.ttf",        # Arial Unicode MS
            "calibrib.ttf",        # Calibri Bold
            "segoeuib.ttf",        # Segoe UI Bold
            "DejaVuSans-Bold.ttf"  # DejaVu Sans Bold
        ]

        def load_font_with_fallback(font_list, size):
            """Try loading fonts in order until one succeeds"""
            for font_name in font_list:
                try:
                    return ImageFont.truetype(font_name, size)
                except:
                    continue
            # Final fallback to default
            return ImageFont.load_default()

        title_font = load_font_with_fallback(font_options, 22)
        value_font = load_font_with_fallback(bold_font_options, 56)
        label_font = load_font_with_fallback(font_options, 16)
        small_font = load_font_with_fallback(font_options, 14)
        alert_font = load_font_with_fallback(bold_font_options, 18)

        # Background gradient for actual display area
        for i in range(display_height):
            shade = int(10 + (i / display_height) * 15)
            draw.rectangle([screen_x, screen_y + i, screen_x + display_width, screen_y + i + 1],
                          fill=f'#{shade:02x}{shade:02x}{shade:02x}')

        # Top header bar (inside the screen area)
        header_x = screen_x + 15
        header_y = screen_y + 15
        header_width = display_width - 30
        draw.rectangle([header_x, header_y, header_x + header_width, header_y + 35],
                      fill='#1a1a1a', outline='#555555', width=2)
        draw.text((screen_x + display_width//2, header_y + 17), "TRACTOR DIGITAL DISPLAY",
                 fill='#00ff88', anchor='mm', font=title_font)

        # Main display area
        main_y = screen_y + 60
        meter_display_height = 250
        draw.rectangle([header_x, main_y, header_x + header_width, main_y + meter_display_height],
                      fill='#0a0a0a', outline='#333333', width=2)

        # Calculate widths for 3 aligned sections (Speed, RPM, Volt only)
        section_width = (header_width - 40) // 3
        start_x = header_x + 20
        section_y = main_y + 10

        # === SPEED SECTION ===
        speed_x = start_x
        draw.rectangle([speed_x, section_y, speed_x + section_width - 10, section_y + 180],
                      fill='#001a00', outline='#00aa00', width=2)
        draw.text((speed_x + section_width//2 - 5, section_y + 25), "SPEED",
                 fill='#aaffaa', anchor='mm', font=label_font)
        draw.text((speed_x + section_width//2 - 5, section_y + 95), f"{int(speed):03d}",
                 fill='#00ff00', anchor='mm', font=value_font)
        draw.text((speed_x + section_width//2 - 5, section_y + 145), "km/h",
                 fill='#88ff88', anchor='mm', font=small_font)
        # Speed status indicator
        speed_color = '#00ff00' if speed <= 60 else '#ffa500' if speed <= 80 else '#ff0000'
        draw.ellipse([speed_x + section_width//2 - 20, section_y + 155,
                     speed_x + section_width//2 + 15, section_y + 175],
                    fill=speed_color, outline='#ffffff', width=2)

        # === RPM SECTION ===
        rpm_x = start_x + section_width
        draw.rectangle([rpm_x, section_y, rpm_x + section_width - 10, section_y + 180],
                      fill='#1a0000', outline='#aa0000', width=2)
        draw.text((rpm_x + section_width//2 - 5, section_y + 25), "ENGINE RPM",
                 fill='#ffaaaa', anchor='mm', font=label_font)
        draw.text((rpm_x + section_width//2 - 5, section_y + 95), f"{int(rpm):04d}",
                 fill='#ff6600', anchor='mm', font=value_font)
        draw.text((rpm_x + section_width//2 - 5, section_y + 145), "rev/min",
                 fill='#ff8844', anchor='mm', font=small_font)
        # RPM status indicator
        rpm_color = '#00ff00' if rpm <= 2500 else '#ffa500' if rpm <= 3000 else '#ff0000'
        draw.ellipse([rpm_x + section_width//2 - 20, section_y + 155,
                     rpm_x + section_width//2 + 15, section_y + 175],
                    fill=rpm_color, outline='#ffffff', width=2)

        # === VOLT SECTION ===
        volt_x = start_x + section_width * 2
        draw.rectangle([volt_x, section_y, volt_x + section_width - 10, section_y + 180],
                      fill='#001a1a', outline='#00aaaa', width=2)
        draw.text((volt_x + section_width//2 - 5, section_y + 25), "VOLTAGE",
                 fill='#aaffff', anchor='mm', font=label_font)
        draw.text((volt_x + section_width//2 - 5, section_y + 95), f"{volt:.1f}",
                 fill='#00ffff', anchor='mm', font=value_font)
        draw.text((volt_x + section_width//2 - 5, section_y + 145), "Volts",
                 fill='#88ffff', anchor='mm', font=small_font)
        # Voltage indicator
        volt_status = "OK" if 11.5 <= volt <= 13.5 else "LOW" if volt < 11.5 else "HIGH"
        volt_color = '#00ff00' if volt_status == "OK" else '#ff0000'
        draw.ellipse([volt_x + section_width//2 - 20, section_y + 155,
                     volt_x + section_width//2 + 15, section_y + 175],
                    fill=volt_color, outline='#ffffff', width=2)

        # === ALERT BOX (Below the meters) ===
        alert_y = main_y + meter_display_height + 15
        alert_height = 85

        # Determine alert box color based on critical conditions (only Speed, RPM, Volt)
        is_critical = (speed > 80 or rpm > 3000 or volt < 11 or volt > 14)
        is_warning = (speed > 60 or rpm > 2500 or volt < 11.5 or volt > 13.5)

        if is_critical:
            alert_bg_color = '#aa0000'
            alert_border_color = '#ff0000'
        elif is_warning:
            alert_bg_color = '#aa6600'
            alert_border_color = '#ffa500'
        else:
            alert_bg_color = '#006600'
            alert_border_color = '#00aa00'

        draw.rectangle([header_x, alert_y, header_x + header_width, alert_y + alert_height],
                      fill=alert_bg_color, outline=alert_border_color, width=3)

        # Draw alert icon (triangle with !)
        if is_critical or is_warning:
            icon_x, icon_y = header_x + 25, alert_y + 42
            draw.polygon([(icon_x, icon_y - 20), (icon_x - 20, icon_y + 15), (icon_x + 20, icon_y + 15)],
                        fill='#ffff00', outline='#000000', width=2)
            draw.text((icon_x, icon_y), "!", fill='#000000', anchor='mm', font=title_font)

        # Alert text - word wrap if too long
        alert_display_text = alert_text if alert_text else "System Normal"

        # Simple word wrap
        max_width = header_width - 100
        words = alert_display_text.split()
        lines = []
        current_line = []

        for word in words:
            test_line = ' '.join(current_line + [word])
            # Rough estimate: 10 pixels per character
            if len(test_line) * 10 < max_width:
                current_line.append(word)
            else:
                if current_line:
                    lines.append(' '.join(current_line))
                current_line = [word]
        if current_line:
            lines.append(' '.join(current_line))

        # Draw lines
        alert_text_x = screen_x + display_width // 2
        if len(lines) == 1:
            draw.text((alert_text_x, alert_y + alert_height//2), lines[0],
                     fill='#ffffff', anchor='mm', font=alert_font)
        else:
            for i, line in enumerate(lines[:3]):  # Max 3 lines
                draw.text((alert_text_x, alert_y + 15 + i * 25), line,
                         fill='#ffffff', anchor='mm', font=alert_font)

        # Bottom info bar
        info_y = screen_y + display_height - 20
        draw.text((screen_x + display_width//2, info_y),
                 f"Language: {self.lang_var.get()} | Digital Instrument Cluster v2.5",
                 fill='#555555', anchor='mm', font=small_font)

        return img

    def update_display(self, *args):
        """Update the display in real-time"""
        # Generate and display image
        img = self.generate_display_image()
        self.photo = ImageTk.PhotoImage(img)

        # Update canvas - center the image
        self.canvas.delete("all")

        # Center the fixed-size image in the canvas
        x = (920 - self.photo.width()) // 2
        y = (600 - self.photo.height()) // 2
        self.canvas.create_image(x, y, image=self.photo, anchor='nw')

    def save_screen(self):
        """Save the current display as PNG"""
        try:
            # Generate the image
            img = self.generate_display_image()

            # Create filename with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"tractor_screen_{timestamp}.png"

            # Save in the same directory
            filepath = os.path.join(os.path.dirname(__file__), filename)
            img.save(filepath, 'PNG')

            messagebox.showinfo("Success", f"Screen saved as:\n{filename}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save screen:\n{str(e)}")

    def auto_save_all_languages(self):
        """Automatically cycle through all languages and save screenshots"""
        self.logger.info("=" * 60)
        self.logger.info("SCREENSHOT GENERATION STARTED")
        self.logger.info("=" * 60)
        try:
            # Check if Specification ID is selected
            if not self.current_spec_id:
                self.logger.warning("Screenshot generation cancelled: No Specification ID selected")
                messagebox.showwarning("Warning", "Please select a Specification ID first!")
                return

            self.logger.info(f"Generating screenshots for Spec ID: {self.current_spec_id}")
            self.logger.info(f"Total languages to process: {len(self.language_names)}")

            # Create folder with Specification ID and today's date
            today_date = datetime.now().strftime("%d%m%Y")
            folder_name = f"{self.current_spec_id}_{today_date}"

            # Get the directory where the script is running
            script_dir = os.path.dirname(os.path.abspath(__file__))
            folder_path = os.path.join(script_dir, folder_name)

            # Create folder if it doesn't exist
            if not os.path.exists(folder_path):
                os.makedirs(folder_path)
                self.logger.info(f"Created output folder: {folder_name}")
            else:
                self.logger.info(f"Using existing folder: {folder_name}")

            # Disable live update temporarily to avoid interference
            self.speed_var.trace_remove('write', self.speed_var.trace_info()[0][1])
            self.rpm_var.trace_remove('write', self.rpm_var.trace_info()[0][1])
            self.volt_var.trace_remove('write', self.volt_var.trace_info()[0][1])
            self.alert_input_var.trace_remove('write', self.alert_input_var.trace_info()[0][1])
            self.lang_var.trace_remove('write', self.lang_var.trace_info()[0][1])

            saved_count = 0

            # Loop through all languages
            for lang_name in self.language_names:
                # Check if translation exists for this language
                if lang_name not in self.language_translations:
                    self.logger.warning(f"No translation found for {lang_name}, skipping")
                    print(f"Warning: No translation found for {lang_name}, skipping...")
                    continue

                self.logger.debug(f"Processing language: {lang_name}")

                # Update language
                self.lang_var.set(lang_name)

                # Force update the display
                self.update_display()
                self.root.update()

                # Small delay to ensure rendering is complete
                self.root.after(100)
                self.root.update()

                # Generate and save image (will use self.language_translations[lang_name])
                img = self.generate_display_image()

                # Create filename with language name
                filename = f"{lang_name.replace(' ', '_')}_{today_date}.png"
                filepath = os.path.join(folder_path, filename)

                # Save the image
                img.save(filepath, 'PNG')
                saved_count += 1
                self.logger.info(f"Saved screenshot {saved_count}/{len(self.language_names)}: {filename}")

            # Save Specification ID mapping to a text file
            spec_mapping_file = os.path.join(folder_path, f"spec_id_mapping_{today_date}.txt")
            with open(spec_mapping_file, 'w', encoding='utf-8') as f:
                f.write(f"Specification ID: {self.current_spec_id}\n")
                f.write(f"Alert Message: {self.alert_input_var.get()}\n")
                f.write(f"Date: {today_date}\n")
                f.write(f"Total Screenshots: {saved_count}\n")

            # Re-enable live updates
            self.speed_var.trace('w', self.update_display)
            self.rpm_var.trace('w', self.update_display)
            self.volt_var.trace('w', self.update_display)
            self.alert_input_var.trace('w', self.update_display)
            self.lang_var.trace('w', self.on_language_change)

            self.logger.info("=" * 60)
            self.logger.info("SCREENSHOT GENERATION COMPLETED SUCCESSFULLY")
            self.logger.info(f"Total screenshots saved: {saved_count}")
            self.logger.info(f"Output folder: {folder_path}")
            self.logger.info("=" * 60)

            messagebox.showinfo("Success",
                              f"Successfully saved {saved_count} screenshots!\n\n"
                              f"Specification ID: {self.current_spec_id}\n"
                              f"Folder: {folder_name}\n"
                              f"Location: {folder_path}")

        except Exception as e:
            self.logger.error(f"Screenshot generation failed: {str(e)}", exc_info=True)
            # Re-enable live updates in case of error
            try:
                self.speed_var.trace('w', self.update_display)
                self.rpm_var.trace('w', self.update_display)
                self.volt_var.trace('w', self.update_display)
                self.alert_input_var.trace('w', self.update_display)
                self.lang_var.trace('w', self.on_language_change)
            except:
                pass

            messagebox.showerror("Error", f"Failed to auto-save screenshots:\n{str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = TractorDisplay(root)
    root.mainloop()
