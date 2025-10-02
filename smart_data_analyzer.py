"""
Smart Data Analyzer
Un'applicazione Python con interfaccia moderna per l'analisi automatica di dati CSV/Excel
con sentiment analysis e visualizzazioni intelligenti.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import numpy as np
import threading
import queue
import os
import sys
import datetime
from typing import Optional, Dict, Any, List, Tuple

# 🔧 CRITICAL MATPLOTLIB CONFIGURATION: Force proper backend and rendering
import matplotlib
matplotlib.use('TkAgg')  # Force TkAgg backend for better tkinter integration
import matplotlib.pyplot as plt
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# Configure matplotlib for better rendering
plt.rcParams['figure.facecolor'] = 'white'
plt.rcParams['axes.facecolor'] = 'white'
plt.rcParams['figure.dpi'] = 100
plt.rcParams['savefig.dpi'] = 100
plt.rcParams['figure.autolayout'] = True

from collections import Counter
import nltk
from nltk.sentiment.vader import SentimentIntensityAnalyzer
import warnings

# Scarica il lexicon VADER se non presente
try:
    nltk.data.find('vader_lexicon')
except LookupError:
    nltk.download('vader_lexicon', quiet=True)

# Configurazione warnings
warnings.filterwarnings('ignore')

# Theme configuration - stessa grafica di app_utils.py
THEMES = {
    "light": {
        "bg": "#192536",
        "fg": "#ffffff",
        "accent": "#FFA801",
        "chart_bg": "#192536",
        "text": "#ffffff"
    }
}

class SmartDataAnalyzer:
    """
    Applicazione moderna per l'analisi intelligente di dati CSV/Excel
    con sentiment analysis automatica e visualizzazioni.
    """
    
    def __init__(self):
        self.root = tk.Tk()
        self.analyzer = SentimentIntensityAnalyzer()
        self.message_queue = queue.Queue()
        
        # State management
        self.filename = None
        self.data = None
        self.text_columns = []
        self.numeric_columns = []
        self.integer_columns = []
        self.sentiment_results = {}
        self.current_theme = "light"
        self.analysis_running = False
        
        # Initialize UI
        self.setup_ui()
        self.configure_styles()
        
        # Set up global scrolling system
        self.setup_global_scrolling()
        
        # Set up window close handler
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        
        # Polling for thread messages
        self.root.after(100, self.process_queue)

    def wrap_text(self, text, max_length=80):
        """Wrap text to multiple lines if it exceeds max_length."""
        import textwrap
        return '\n'.join(textwrap.wrap(text, width=max_length))

    def setup_global_scrolling(self):
        """Sets up global scrolling system for all sections."""
        self.current_scrollable_widget = None
        
        # Global mousewheel handler
        def global_mousewheel(event):
            """Handles mousewheel events globally based on current widget under cursor."""
            
            # Get widget under cursor
            try:
                x, y = self.root.winfo_pointerxy()
                widget = self.root.winfo_containing(x, y)
            except:
                return
            
            # Find the appropriate scrollable canvas
            scrollable_canvas = self.find_scrollable_canvas(widget)
            
            if scrollable_canvas:
                # Determine scroll direction and amount
                if event.num == 4:  # Linux scroll up
                    delta = -3  # Increased scroll speed
                elif event.num == 5:  # Linux scroll down  
                    delta = 3   # Increased scroll speed
                else:  # Windows/macOS
                    # Better handling for different scroll speeds
                    raw_delta = event.delta
                    if abs(raw_delta) > 120:
                        # High precision scrolling (like touchpad)
                        delta = int(-1 * (raw_delta / 40))  # Smoother for touchpad
                    else:
                        # Regular mouse wheel
                        delta = int(-1 * (raw_delta / 120)) * 3  # 3 lines per click
                
                # Apply scrolling with bounds checking and smoother movement
                try:
                    # Limit delta to prevent too-fast scrolling
                    if abs(delta) > 10:
                        delta = 10 if delta > 0 else -10
                    
                    scrollable_canvas.yview_scroll(delta, "units")
                except:
                    pass
                    
                return "break"  # Prevent event propagation
        
        # Bind global mousewheel events
        self.root.bind_all("<MouseWheel>", global_mousewheel, add="+")
        self.root.bind_all("<Button-4>", global_mousewheel, add="+") 
        self.root.bind_all("<Button-5>", global_mousewheel, add="+")
        
        # Add keyboard scrolling support (Page Up/Down, Arrow keys)
        def global_keyboard_scroll(event):
            """Handles keyboard scrolling events."""
            try:
                selected_tab = self.notebook.select()
                tab_text = self.notebook.tab(selected_tab, "text")
            except:
                return
                
            scrollable_widget = None
            
            if tab_text == "Grafici":
                scrollable_widget = getattr(self, 'chart_canvas', None)
            elif tab_text == "Sentiment Analysis":
                scrollable_widget = getattr(self, 'sentiment_canvas', None)
            
            if scrollable_widget:
                if event.keysym == "Prior":  # Page Up
                    scrollable_widget.yview_scroll(-10, "units")
                    return "break"
                elif event.keysym == "Next":  # Page Down
                    scrollable_widget.yview_scroll(10, "units") 
                    return "break"
                elif event.keysym == "Up":  # Arrow Up
                    scrollable_widget.yview_scroll(-3, "units")
                    return "break"
                elif event.keysym == "Down":  # Arrow Down
                    scrollable_widget.yview_scroll(3, "units")
                    return "break"
        
        # Bind keyboard events
        self.root.bind_all("<Prior>", global_keyboard_scroll, add="+")  # Page Up
        self.root.bind_all("<Next>", global_keyboard_scroll, add="+")   # Page Down
        self.root.bind_all("<Up>", global_keyboard_scroll, add="+")     # Arrow Up  
        self.root.bind_all("<Down>", global_keyboard_scroll, add="+")   # Arrow Down

    def find_scrollable_canvas(self, widget):
        """Finds the appropriate scrollable canvas for a given widget."""
        if not widget:
            return None
            
        # Get current selected tab
        try:
            selected_tab = self.notebook.select()
            tab_text = self.notebook.tab(selected_tab, "text")
        except:
            return None
        
        # Return appropriate canvas based on current tab
        if tab_text == "Grafici":
            # For Grafici tab, let the canvas handle its own scrolling
            # Return None to prevent global scroll interference
            return None
        elif tab_text == "Sentiment Analysis":
            # First check if we're over the sentiment canvas
            sentiment_canvas = getattr(self, 'sentiment_canvas', None)
            if sentiment_canvas:
                # Check if cursor is over the canvas area
                try:
                    canvas_x = sentiment_canvas.winfo_rootx()
                    canvas_y = sentiment_canvas.winfo_rooty()
                    canvas_w = sentiment_canvas.winfo_width()
                    canvas_h = sentiment_canvas.winfo_height()
                    
                    cursor_x, cursor_y = self.root.winfo_pointerxy()
                    
                    if (canvas_x <= cursor_x <= canvas_x + canvas_w and 
                        canvas_y <= cursor_y <= canvas_y + canvas_h):
                        return sentiment_canvas
                except:
                    pass
            
            # Otherwise, check for scrollable widgets like the sentiment tree
            current_widget = widget
            while current_widget:
                if hasattr(current_widget, 'yview_scroll'):
                    class ScrollableWidgetWrapper:
                        def __init__(self, scrollable_widget):
                            self.widget = scrollable_widget
                        
                        def yview_scroll(self, delta, units):
                            try:
                                self.widget.yview_scroll(delta, units)
                            except:
                                pass
                    
                    return ScrollableWidgetWrapper(current_widget)
                current_widget = current_widget.master
            return None
        elif tab_text == "Preview":
            # For Preview tab, check if we're over the treeview and enable scrolling
            current_widget = widget
            while current_widget:
                if hasattr(current_widget, 'yview_scroll'):
                    # This is a scrollable widget like Treeview or Text
                    class ScrollableWidgetWrapper:
                        def __init__(self, scrollable_widget):
                            self.widget = scrollable_widget
                        
                        def yview_scroll(self, delta, units):
                            try:
                                self.widget.yview_scroll(delta, units)
                            except:
                                pass
                    
                    return ScrollableWidgetWrapper(current_widget)
                current_widget = current_widget.master
            return None
        elif tab_text == "Riepilogo":
            # For Summary tab, check if we're over the log text area
            current_widget = widget
            while current_widget:
                if hasattr(current_widget, 'yview_scroll') and hasattr(current_widget, 'get'):
                    # This is likely the ScrolledText widget
                    class ScrollableWidgetWrapper:
                        def __init__(self, scrollable_widget):
                            self.widget = scrollable_widget
                        
                        def yview_scroll(self, delta, units):
                            try:
                                self.widget.yview_scroll(delta, units)
                            except:
                                pass
                    
                    return ScrollableWidgetWrapper(current_widget)
                current_widget = current_widget.master
            return None
        
        return None
    
    def bind_matplotlib_scroll(self, matplotlib_canvas, parent_canvas):
        """Binds mouse wheel events to matplotlib canvas to forward to parent scrollable canvas."""
        def on_matplotlib_scroll(event):
            """Handle scroll events on matplotlib canvas and forward to parent."""
            if event.delta:
                delta = -1 * (event.delta / 120)
            else:
                delta = -1 if event.num == 4 else 1
            
            # Forward scroll to parent canvas
            try:
                parent_canvas.yview_scroll(int(delta), "units")
            except:
                pass
        
        # Get the tkinter widget from matplotlib canvas
        tk_widget = matplotlib_canvas.get_tk_widget()
        
        # Bind scroll events to the matplotlib widget
        tk_widget.bind("<MouseWheel>", on_matplotlib_scroll)
        tk_widget.bind("<Button-4>", on_matplotlib_scroll)
        tk_widget.bind("<Button-5>", on_matplotlib_scroll)
    
    def setup_ui(self):
        """Sets up the main user interface using the same style as app_utils.py."""
        self.root.title("Smart Data Analyzer Pro")
        self.root.geometry("1200x800")
        self.root.minsize(1000, 700)

        # Automatically maximize the window on startup (cross-platform)
        try:
            import platform
            if platform.system() == "Windows":
                self.root.state('zoomed')  # Windows
            else:
                # For Linux/macOS, use alternative method
                self.root.attributes('-zoomed', True)  # Linux
        except Exception as e:
            # Fallback: if maximization fails, just use fullscreen geometry
            try:
                self.root.geometry(f"{self.root.winfo_screenwidth()}x{self.root.winfo_screenheight()}+0+0")
            except Exception:
                print(f"Warning: Could not maximize window: {e}")

        self.create_menu()

        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Control frame at the top
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=5)

        # File operations frame
        file_frame = ttk.LabelFrame(control_frame, text="File Operations")
        file_frame.pack(side=tk.LEFT, padx=5, pady=5, fill=tk.X)

        self.btn_open = ttk.Button(file_frame, text="Carica File CSV/Excel", command=self.open_file)
        self.btn_open.pack(side=tk.LEFT, padx=5, pady=5)

        self.btn_analyze = ttk.Button(file_frame, text="Analizza Dati", command=self.start_analysis, state=tk.DISABLED)
        self.btn_analyze.pack(side=tk.LEFT, padx=5, pady=5)

        self.btn_export = ttk.Button(file_frame, text="Esporta Risultati", command=self.export_results, state=tk.DISABLED)
        self.btn_export.pack(side=tk.LEFT, padx=5, pady=5)

        # Analysis info frame
        info_frame = ttk.LabelFrame(control_frame, text="Info Analisi")
        info_frame.pack(side=tk.RIGHT, padx=5, pady=5)

        self.info_label = ttk.Label(info_frame, text="Nessun file caricato")
        self.info_label.pack(padx=10, pady=5)

        # Status frame
        status_frame = ttk.Frame(main_frame)
        status_frame.pack(fill=tk.X, pady=5)

        self.status_label = ttk.Label(status_frame, text="Ready - Nessun file selezionato")
        self.status_label.pack(side=tk.LEFT, padx=10)

        self.progress = ttk.Progressbar(status_frame, mode='indeterminate', length=200)
        self.progress.pack(side=tk.LEFT, padx=10)

        self.file_info_label = ttk.Label(status_frame, text="")
        self.file_info_label.pack(side=tk.RIGHT, padx=10)

        # Main notebook for tabs
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # Bind tab change event to update scroll regions
        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_changed)

        # Preview tab
        self.preview_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.preview_frame, text="Preview")
        self.setup_preview_area()

        # Charts tab
        self.charts_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.charts_frame, text="Grafici")
        self.setup_charts_area()

        # Sentiment tab
        self.sentiment_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.sentiment_frame, text="Sentiment Analysis")
        self.setup_sentiment_area()

        # Summary tab
        self.summary_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.summary_frame, text="Riepilogo")
        self.setup_summary_area()

        self.apply_theme()
    
    def create_menu(self):
        """Creates the application menu bar."""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)

        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=file_menu)
        file_menu.add_command(label="Apri File CSV/Excel...", command=self.open_file)
        file_menu.add_command(label="Esporta Risultati...", command=self.export_results)
        file_menu.add_separator()
        file_menu.add_command(label="Esci", command=self.on_close)

        analysis_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Analisi", menu=analysis_menu)
        analysis_menu.add_command(label="Avvia Analisi", command=self.start_analysis)
        analysis_menu.add_command(label="Pulisci Risultati", command=self.clear_results)

        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Aiuto", menu=help_menu)
        help_menu.add_command(label="Info", command=self.show_about)

    def setup_preview_area(self):
        """Sets up the data preview area."""
        preview_container = ttk.Frame(self.preview_frame)
        preview_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.preview_label = ttk.Label(preview_container, text="Nessun file caricato", style='Title.TLabel')
        self.preview_label.pack(fill=tk.X, padx=5, pady=5)

        # Data preview frame
        data_frame = ttk.LabelFrame(preview_container, text="Anteprima Dati")
        data_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        # Treeview for data preview
        self.preview_tree = ttk.Treeview(data_frame, height=15)
        
        # Scrollbars
        y_scrollbar = ttk.Scrollbar(data_frame, orient=tk.VERTICAL, command=self.preview_tree.yview)
        x_scrollbar = ttk.Scrollbar(data_frame, orient=tk.HORIZONTAL, command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=y_scrollbar.set, xscrollcommand=x_scrollbar.set)

        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        y_scrollbar.grid(row=0, column=1, sticky="ns")
        x_scrollbar.grid(row=1, column=0, sticky="ew")

        data_frame.columnconfigure(0, weight=1)
        data_frame.rowconfigure(0, weight=1)

    def setup_charts_area(self):
        """Sets up the charts area with direct matplotlib integration - NO NESTED NOTEBOOK."""
        # Remove the nested notebook structure - put charts directly in the main frame
        self.setup_scrollable_chart_area()

    def setup_scrollable_chart_area(self):
        """SOLUZIONE FINALE: Canvas creato subito con controlli di sicurezza"""
        
        # Create main container directly in charts_frame
        container = ttk.Frame(self.charts_frame)
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Add title for the charts section
        title_frame = ttk.Frame(container)
        title_frame.pack(fill=tk.X, pady=(0, 10))
        
        title_label = ttk.Label(
            title_frame, 
            text="📊 Grafici Valori Numerici", 
            font=('Segoe UI', 14, 'bold'),
            foreground='#2E86C1'
        )
        title_label.pack()
        
        # 🎯 CANVAS SUBITO: Crea Canvas immediatamente (non dinamicamente)
        # Canvas principale con scrollbar
        self.chart_canvas = tk.Canvas(
            container,
            bg="#192536",
            highlightthickness=0
        )
        
        # Scrollbar verticale
        v_scrollbar = ttk.Scrollbar(
            container, 
            orient=tk.VERTICAL, 
            command=self.chart_canvas.yview
        )
        
        # Layout corretto
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.chart_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.chart_canvas.configure(yscrollcommand=v_scrollbar.set)
        
        # Frame scrollabile interno
        self.scrollable_chart_frame = ttk.Frame(self.chart_canvas)
        self.chart_canvas_window = self.chart_canvas.create_window(
            0, 0, 
            anchor='nw', 
            window=self.scrollable_chart_frame
        )
        
        # Salva riferimento container per compatibilità
        self.chart_container = container
        
        # Bind per aggiornamento scroll region
        self.scrollable_chart_frame.bind('<Configure>', self._on_chart_frame_configure)
        
        # Bind mouse wheel per scrolling
        def _on_mousewheel(event):
            if event.delta:
                delta = -1 * (event.delta / 120)
            else:
                delta = -1 if event.num == 4 else 1
            self.chart_canvas.yview_scroll(int(delta), "units")
            
        self.chart_canvas.bind("<MouseWheel>", _on_mousewheel)
        self.chart_canvas.bind("<Button-4>", _on_mousewheel) 
        self.chart_canvas.bind("<Button-5>", _on_mousewheel)
    
    def create_dynamic_canvas(self):
        """Crea il Canvas dinamicamente quando necessario"""
        if self.chart_canvas is not None:
            return  # Canvas già creato
        
        # 🔒 CONTROLLO SICUREZZA: Verifica che il container esista
        if not hasattr(self, 'chart_container') or self.chart_container is None:
            self.log_message("❌ Errore: chart_container non disponibile", "ERROR")
            return
        
        # Rimuovi placeholder
        if hasattr(self, 'placeholder_label') and self.placeholder_label:
            self.placeholder_label.destroy()
        
        try:
            # 🎯 SOLUZIONE DEFINITIVA: Layout Canvas ottimizzato per scrolling
            
            # Crea frame dedicato per Canvas + Scrollbar
            canvas_container = ttk.Frame(self.chart_container)
            canvas_container.pack(fill=tk.BOTH, expand=True)
            
            # Canvas con configurazione ottimizada
            self.chart_canvas = tk.Canvas(
                canvas_container,
                bg="#192536",
                highlightthickness=0,
                width=1000,
                height=400
            )
            
            # Scrollbar verticale
            v_scrollbar = ttk.Scrollbar(
                canvas_container, 
                orient=tk.VERTICAL, 
                command=self.chart_canvas.yview
            )
            
            # Layout ottimizzato: scrollbar prima, canvas dopo
            v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            self.chart_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            
            # Configurazione scrolling
            self.chart_canvas.configure(yscrollcommand=v_scrollbar.set)
            
            # Frame scrollabile interno
            self.scrollable_chart_frame = ttk.Frame(self.chart_canvas)
            self.chart_canvas_window = self.chart_canvas.create_window(
                0, 0, 
                anchor='nw', 
                window=self.scrollable_chart_frame
            )
            
            # 🔄 CORREZIONE LAYOUT: Forza ridimensionamento corretto
            def fix_canvas_layout():
                canvas_container.update_idletasks()
                self.chart_canvas.update_idletasks()
                # Imposta dimensioni minime se necessario
                current_width = self.chart_canvas.winfo_width()
                current_height = self.chart_canvas.winfo_height()
                if current_width <= 1 or current_height <= 1:
                    self.chart_canvas.configure(width=1000, height=400)
                    self.chart_canvas.update()
                    
            # Applica correzione dopo creazione
            self.root.after(50, fix_canvas_layout)
            self.root.after(150, fix_canvas_layout)
            
            # Bind per aggiornamento scroll region
            self.scrollable_chart_frame.bind('<Configure>', self._on_chart_frame_configure)
            
            # Bind mouse wheel per scrolling
            def _on_mousewheel(event):
                if event.delta:
                    delta = -1 * (event.delta / 120)
                else:
                    delta = -1 if event.num == 4 else 1
                self.chart_canvas.yview_scroll(int(delta), "units")
                
            self.chart_canvas.bind("<MouseWheel>", _on_mousewheel)
            self.chart_canvas.bind("<Button-4>", _on_mousewheel) 
            self.chart_canvas.bind("<Button-5>", _on_mousewheel)
            
            # 🔄 AGGIORNAMENTO FORZATO: Assicura che il Canvas si ridimensioni correttamente
            self.chart_container.update_idletasks()
            self.chart_canvas.update_idletasks()
            
        except Exception as e:
            self.log_message(f"❌ Errore creazione Canvas dinamico: {str(e)}", "ERROR")
            # Reset variabili se la creazione fallisce
            self.chart_canvas = None
            self.scrollable_chart_frame = None
        
    def _on_chart_frame_configure(self, event):
        """Aggiorna scroll region quando il frame cambia - VERSIONE MIGLIORATA"""
        # 🔒 CONTROLLI SICUREZZA: Canvas e frame potrebbero non essere ancora creati
        if self.chart_canvas is None or self.scrollable_chart_frame is None:
            return  # Componenti non ancora creati, ignora evento
        
        try:
            # Forza aggiornamento completo del frame
            self.scrollable_chart_frame.update_idletasks()
            
            # Calcola dimensioni reali del frame
            frame_width = self.scrollable_chart_frame.winfo_reqwidth()
            frame_height = self.scrollable_chart_frame.winfo_reqheight()
            
            # Usa le dimensioni del frame invece di bbox se più accurate
            canvas_bbox = self.chart_canvas.bbox("all")
            
            if canvas_bbox and frame_height > 0:
                # Usa la dimensione maggiore tra bbox e frame per sicurezza
                bbox_height = canvas_bbox[3] - canvas_bbox[1]
                final_height = max(bbox_height, frame_height)
                final_width = max(canvas_bbox[2] - canvas_bbox[0], frame_width)
                
                scroll_region = (0, 0, final_width, final_height)
                self.chart_canvas.configure(scrollregion=scroll_region)
                
                # 🔄 AGGIORNA CANVAS WINDOW: Assicura che la window sia dimensionata correttamente
                if hasattr(self, 'chart_canvas_window'):
                    self.chart_canvas.itemconfig(self.chart_canvas_window, width=frame_width)
                
            elif frame_height > 0:
                # Fallback usando dimensioni del frame
                scroll_region = (0, 0, max(frame_width, 1200), frame_height)
                self.chart_canvas.configure(scrollregion=scroll_region)
                
            else:
                # Emergency fallback
                self.chart_canvas.configure(scrollregion=(0, 0, 1200, 50000))
                
        except Exception as e:
            # Fallback silenzioso in caso di errori
            self.chart_canvas.configure(scrollregion=(0, 0, 1200, 50000))
        
    def _on_sentiment_frame_configure(self, event):
        """Aggiorna scroll region del sentiment canvas quando il frame cambia"""
        # 🔒 CONTROLLO SICUREZZA: Sentiment canvas potrebbe non essere ancora creato
        if not hasattr(self, 'sentiment_canvas') or self.sentiment_canvas is None:
            return  # Canvas non ancora creato, ignora evento
            
        try:
            self.sentiment_canvas.configure(scrollregion=self.sentiment_canvas.bbox("all"))
        except Exception:
            # Fallback silenzioso se bbox fallisce
            pass

    def setup_sentiment_area(self):
        """Sets up the sentiment analysis results area with scrollable charts."""
        sentiment_container = ttk.Frame(self.sentiment_frame)
        sentiment_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.sentiment_label = ttk.Label(sentiment_container, text="Risultati Sentiment Analysis", style='Title.TLabel')
        self.sentiment_label.pack(fill=tk.X, padx=5, pady=5)

        # Scrollable sentiment charts frame
        charts_label_frame = ttk.LabelFrame(sentiment_container, text="Grafici Sentiment")
        charts_label_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        # Create scrollable canvas for sentiment charts
        self.sentiment_canvas = tk.Canvas(charts_label_frame, highlightthickness=0)
        sentiment_y_scrollbar = ttk.Scrollbar(charts_label_frame, orient=tk.VERTICAL, command=self.sentiment_canvas.yview)

        self.sentiment_scrollable_frame = ttk.Frame(self.sentiment_canvas)

        self.sentiment_scrollable_frame.bind(
            "<Configure>",
            self._on_sentiment_frame_configure
        )
        
        self.sentiment_canvas.create_window((0, 0), window=self.sentiment_scrollable_frame, anchor="nw")
        self.sentiment_canvas.configure(yscrollcommand=sentiment_y_scrollbar.set)

        # Bind mouse wheel per scrolling sentiment charts
        def _on_sentiment_mousewheel(event):
            if event.delta:
                delta = -1 * (event.delta / 120)
            else:
                delta = -1 if event.num == 4 else 1
            self.sentiment_canvas.yview_scroll(int(delta), "units")
            
        self.sentiment_canvas.bind("<MouseWheel>", _on_sentiment_mousewheel)
        self.sentiment_canvas.bind("<Button-4>", _on_sentiment_mousewheel) 
        self.sentiment_canvas.bind("<Button-5>", _on_sentiment_mousewheel)

        self.sentiment_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sentiment_y_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def setup_summary_area(self):
        """Sets up the summary area with overall statistics."""
        summary_container = ttk.Frame(self.summary_frame)
        summary_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.summary_title = ttk.Label(
            summary_container,
            text="Riepilogo Analisi",
            style='Title.TLabel'
        )
        self.summary_title.pack(pady=10)

        # Statistics frame
        stats_frame = ttk.LabelFrame(summary_container, text="Statistiche Generali")
        stats_frame.pack(fill=tk.X, pady=10)

        self.stats_content = ttk.Frame(stats_frame)
        self.stats_content.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    def configure_styles(self):
        """Configures ttk styles for the application - same as app_utils.py."""
        style = ttk.Style()
        theme = THEMES[self.current_theme]

        style.configure('TButton', font=('Segoe UI', 10), background=theme['accent'], foreground=theme['text'])
        style.configure('TLabel', font=('Segoe UI', 9))
        style.configure('Title.TLabel', font=('Segoe UI', 12, 'bold'))
        style.configure('Treeview', font=('Segoe UI', 10))
        style.configure('Treeview.Heading', font=('Segoe UI', 10, 'bold'))

        # Notebook tab styles
        style.configure('TNotebook.Tab',
            font=('Segoe UI', 10, 'bold'),
            background=theme['bg'],
            foreground=theme['fg'],
            padding=(12, 6)
        )
        style.map('TNotebook.Tab',
            background=[
                ('selected', theme['accent']),
                ('active', theme['fg'])
            ],
            foreground=[
                ('selected', theme['text']),
                ('active', '#192536')
            ]
        )

        style.map('TButton',
            background=[
                ('active', theme['fg']),
                ('disabled', '#ffffff')
            ],
            foreground=[
                ('active', '#192536'),
                ('disabled', '#c5c5c5')
            ]
        )
        style.map('Treeview.Heading',
            background=[('active', theme['fg'])],
            foreground=[('active', '#192536')]
        )

    def apply_theme(self):
        """Applies the current theme to all UI elements - same as app_utils.py."""
        theme = THEMES[self.current_theme]

        style = ttk.Style()
        style.theme_use('default')

        style.configure('.', background=theme['bg'], foreground=theme['fg'])
        style.configure('TButton', background=theme['accent'])
        style.configure('TLabel', background=theme['bg'], foreground=theme['fg'])
        style.configure('TFrame', background=theme['bg'])
        style.configure('TLabelframe', background=theme['bg'])
        style.configure('TLabelframe.Label', background=theme['bg'], foreground=theme['fg'])
        style.configure('TNotebook', background=theme['bg'])
        style.configure('TNotebook.Tab', background=theme['bg'], foreground=theme['fg'])
        style.configure('Treeview', background=theme['bg'], fieldbackground=theme['bg'], foreground=theme['fg'])
        style.configure('Treeview.Heading', background=theme['accent'], foreground=theme['fg'])

        self.root.configure(bg=theme['bg'])
        if hasattr(self, 'chart_canvas') and self.chart_canvas is not None:
            self.chart_canvas.configure(bg=theme['bg'])
        if hasattr(self, 'sentiment_canvas') and self.sentiment_canvas is not None:
            self.sentiment_canvas.configure(bg=theme['bg'])

    def open_file(self):
        """Opens a CSV or Excel file and displays preview."""
        filename = filedialog.askopenfilename(
            title="Seleziona file CSV o Excel",
            filetypes=[
                ('File supportati', '*.csv;*.xlsx;*.xls'),
                ('File CSV', '*.csv'),
                ('File Excel', '*.xlsx;*.xls'),
                ('Tutti i file', '*.*')
            ]
        )

        if not filename:
            return

        try:
            self.clear_results()
            self.log_message("📁 Caricamento file in corso...")
            
            # Load file based on extension
            ext = os.path.splitext(filename)[1].lower()
            if ext == '.csv':
                self.data = pd.read_csv(filename, encoding='utf-8')
            elif ext in ['.xlsx', '.xls']:
                self.data = pd.read_excel(filename)
            else:
                # Try CSV first, then Excel
                try:
                    self.data = pd.read_csv(filename, encoding='utf-8')
                except:
                    self.data = pd.read_excel(filename)

            self.filename = filename
            self.analyze_columns()
            self.update_preview()
            self.update_status()
            
            self.btn_analyze.config(state=tk.NORMAL)
            self.log_message(f"✅ File caricato con successo: {os.path.basename(filename)}")
            self.log_message(f"📊 Righe: {len(self.data)}, Colonne: {len(self.data.columns)}")
            
        except Exception as e:
            messagebox.showerror("Errore", f"Errore nel caricamento del file:\n{str(e)}")
            self.log_message(f"❌ Errore caricamento: {str(e)}", "ERROR")

    def analyze_columns(self):
        """Analyzes columns to determine data types automatically."""
        self.text_columns = []
        self.numeric_columns = []
        self.integer_columns = []
        
        for column in self.data.columns:
            # Check if column contains mostly text
            non_null_values = self.data[column].dropna()
            if len(non_null_values) == 0:
                continue
                
            # Count text vs numeric values
            text_count = 0
            numeric_count = 0
            integer_count = 0
            
            for value in non_null_values.head(100):  # Sample first 100 values
                try:
                    # Try to convert to number
                    numeric_val = pd.to_numeric(value)
                    numeric_count += 1
                    
                    # Check if it's an integer
                    if isinstance(numeric_val, (int, np.integer)) or (isinstance(numeric_val, float) and numeric_val.is_integer()):
                        integer_count += 1
                        
                except (ValueError, TypeError):
                    # It's text
                    if isinstance(value, str) and len(str(value).strip()) > 0:
                        text_count += 1
            
            total_sample = len(non_null_values.head(100))
            
            # Classify column based on content
            if text_count > total_sample * 0.7:  # >70% text
                self.text_columns.append(column)
            elif integer_count > total_sample * 0.7:  # >70% integers
                self.integer_columns.append(column)
            elif numeric_count > total_sample * 0.7:  # >70% numeric
                self.numeric_columns.append(column)
        
        self.log_message(f"🔤 Colonne testo: {len(self.text_columns)}")
        self.log_message(f"🔢 Colonne numeriche: {len(self.numeric_columns)}")
        self.log_message(f"1️⃣ Colonne intere: {len(self.integer_columns)}")

    def update_preview(self):
        """Updates the data preview area."""
        try:
            # Clear existing data
            for item in self.preview_tree.get_children():
                self.preview_tree.delete(item)
            
            # Configure treeview columns
            columns = list(self.data.columns)
            self.preview_tree["columns"] = columns
            self.preview_tree["show"] = "headings"
            
            for col in columns:
                self.preview_tree.heading(col, text=col)
                self.preview_tree.column(col, width=120, minwidth=80)
            
            # Insert all data (no row limit)
            for _, row in self.data.iterrows():
                values = [str(row[col])[:100] if pd.notna(row[col]) else "" for col in columns]
                self.preview_tree.insert("", "end", values=values)
            
            filename = os.path.basename(self.filename) if self.filename else "File"
            self.preview_label.config(text=f"Anteprima: {filename} (Prime 50 righe)")
                        
        except Exception as e:
            self.log_message(f"❌ Errore aggiornamento preview: {str(e)}", "ERROR")

    def update_status(self):
        """Updates the status display."""
        if self.data is not None:
            filename = os.path.basename(self.filename)
            file_size = os.path.getsize(self.filename) / (1024 * 1024)
            
            self.status_label.config(text=f"Caricato: {filename}")
            self.file_info_label.config(text=f"Dimensioni: {file_size:.2f} MB")
            self.info_label.config(text=f"{len(self.data)} righe, {len(self.data.columns)} colonne")
        else:
            self.status_label.config(text="Nessun file caricato")
            self.file_info_label.config(text="")
            self.info_label.config(text="Nessun file caricato")

    def start_analysis(self):
        """Starts the complete data analysis."""
        if self.analysis_running:
            messagebox.showwarning("Analisi in corso", "Un'analisi è già in corso!")
            return

        if self.data is None:
            messagebox.showwarning("Nessun file", "Carica prima un file CSV o Excel.")
            return

        def analysis_worker():
            try:
                self.log_message("🔍 Avvio analisi completa dei dati...")
                
                # Sentiment analysis for text columns
                if self.text_columns:
                    self.log_message("💭 Analisi sentiment in corso...")
                    self.perform_sentiment_analysis()
                    self.log_message("✅ Sentiment analysis completata")
                
                # Generate charts for integer columns
                if self.integer_columns:
                    self.log_message("📊 Generazione grafici per valori interi...")
                    self.generate_integer_charts()
                    self.log_message("✅ Grafici valori interi completati")
                
                # Generate sentiment charts
                if self.sentiment_results:
                    self.log_message("📈 Generazione grafici sentiment...")
                    self.generate_sentiment_charts()
                    self.log_message("✅ Grafici sentiment completati")
                
                # Update summary
                self.update_summary()
                
                self.btn_export.config(state=tk.NORMAL)
                self.log_message("🎉 Analisi completata con successo!")
                
                # Switch to charts tab and force scroll region update
                self.notebook.select(1)
                self.root.after(200, self.update_chart_scroll_region)
                self.root.after(300, self.update_chart_scroll_region)  # Double refresh for safety
                
            except Exception as e:
                self.log_message(f"❌ Errore durante l'analisi: {str(e)}", "ERROR")
                raise

        self.run_in_thread(analysis_worker)

    def perform_sentiment_analysis(self):
        """Performs advanced sentiment analysis with multi-layered classification for maximum precision."""
        self.sentiment_results = {}
        
        for column in self.text_columns:
            self.log_message(f"🔍 Analisi sentiment avanzata colonna: {column}")
            
            # Get non-null text values and pre-process
            text_values = self.data[column].dropna().astype(str)
            text_values = text_values[text_values.str.len() > 2]  # Minimum 3 characters
            
            if len(text_values) == 0:
                continue
            
            # Advanced sentiment analysis with multiple criteria
            sentiments = {'positive': 0, 'negative': 0, 'neutral': 0}
            sentiment_examples = {'positive': [], 'negative': [], 'neutral': []}
            detailed_scores = []  # For debugging and analysis
            
            for text in text_values:
                try:
                    # Clean text for better analysis
                    cleaned_text = text.strip().lower()
                    
                    # Skip very short texts (testi troppo corti difficilmente hanno sentiment chiaro)
                    if len(cleaned_text) < 3:
                        sentiments['neutral'] += 1
                        continue
                    
                    # Get VADER scores
                    scores = self.analyzer.polarity_scores(text)
                    compound = scores['compound']
                    positive = scores['pos']
                    negative = scores['neg']
                    neutral = scores['neu']
                    
                    # ALGORITMO AVANZATO MULTI-CRITERIO per massima precisione
                    sentiment_class = 'neutral'  # Default
                    confidence = 0
                    
                    # CRITERIO 1: Compound score SUPER OTTIMIZZATO per questionari reali
                    if compound >= 0.08:  # Soglia molto bassa per catturare anche sentiment moderato
                        sentiment_class = 'positive'
                        confidence += abs(compound) * 150  # Boost ancora maggiore
                    elif compound <= -0.06:  # Soglia estremamente bassa per negativi nascosti
                        sentiment_class = 'negative'
                        confidence += abs(compound) * 150
                    
                    # CRITERIO 2: Componenti individuali ULTRA SENSIBILI per questionari
                    pos_threshold = 0.18  # Soglia ancora più bassa per positività sottile
                    neg_threshold = 0.12  # Soglia ancora più bassa per negatività nascosta
                    
                    if positive >= pos_threshold and negative < 0.35:
                        if sentiment_class == 'positive':
                            confidence += 50  # Boost maggiore
                        elif sentiment_class == 'neutral' and compound >= -0.05:  # Anche compound leggermente negativo
                            sentiment_class = 'positive'
                            confidence += 35
                    
                    if negative >= neg_threshold and positive < 0.40:
                        if sentiment_class == 'negative':
                            confidence += 50  # Boost maggiore
                        elif sentiment_class == 'neutral' and compound <= 0.05:  # Anche compound leggermente positivo
                            sentiment_class = 'negative'
                            confidence += 35
                    
                    # CRITERIO 3: Rapporto positive/negative ottimizzato per recensioni
                    if positive > 0 and negative > 0:
                        ratio = positive / negative
                        if ratio >= 1.5 and compound >= -0.1:  # Rapporto più basso, compound più permissivo
                            sentiment_class = 'positive'
                            confidence += 30
                        elif ratio <= 0.7 and compound <= 0.1:  # Rapporto più alto, compound più permissivo
                            sentiment_class = 'negative'
                            confidence += 30
                    
                    # CRITERIO 4: Parole chiave specializzate per recensioni
                    positive_indicators = ['ottimo', 'fantastico', 'eccellente', 'perfetto', 'incredibile', 
                                         'meraviglioso', 'straordinario', 'magnifico', 'stupendo', 'brillante',
                                         'bello', 'buono', 'grande', 'super', 'soddisfatto', 'contento',
                                         'consiglio', 'ricomprerò', 'qualità', 'eccezionale', 'cortese',
                                         'competente', 'professionale', 'rapido', 'affidabile', 'disponibile',
                                         'great', 'excellent', 'amazing', 'perfect', 'wonderful', 'fantastic',
                                         'awesome', 'outstanding', 'superb', 'marvelous', 'good', 'nice',
                                         'beautiful', 'love', 'like', 'satisfied', 'happy', 'recommend']
                    
                    negative_indicators = ['terribile', 'orribile', 'pessimo', 'disgustoso', 'inaccettabile',
                                         'deludente', 'frustrante', 'irritante', 'fastidioso', 'problematico',
                                         'brutto', 'cattivo', 'male', 'sbagliato', 'difficile', 'scadente',
                                         'impreparato', 'maleducato', 'scortese', 'disorganizzato', 'spreco',
                                         'delusione', 'difetti', 'inesistente', 'mai più',
                                         'terrible', 'horrible', 'awful', 'disgusting', 'unacceptable',
                                         'disappointing', 'frustrating', 'annoying', 'problematic', 'worst',
                                         'bad', 'ugly', 'wrong', 'hate', 'dislike', 'poor', 'waste']
                    
                    text_lower = cleaned_text
                    pos_keywords = sum(1 for word in positive_indicators if word in text_lower)
                    neg_keywords = sum(1 for word in negative_indicators if word in text_lower)
                    
                    if pos_keywords > neg_keywords and pos_keywords >= 1:  # Anche solo 1 parola chiave positiva
                        if sentiment_class != 'negative':  # Rimuovo controllo compound troppo restrittivo
                            sentiment_class = 'positive'
                            confidence += pos_keywords * 25  # Peso maggiore
                    elif neg_keywords > pos_keywords and neg_keywords >= 1:  # Anche solo 1 parola chiave negativa
                        if sentiment_class != 'positive':  # Rimuovo controllo compound troppo restrittivo
                            sentiment_class = 'negative'
                            confidence += neg_keywords * 25
                    
                    # CRITERIO 5: Frasi tipiche delle recensioni
                    positive_phrases = ['lo consiglio', 'lo ricomprerò', 'molto soddisfatto', 'supera le aspettative',
                                      'oltre ogni aspettativa', 'straconsigliato', 'super consigliato', 
                                      'molto contento', 'esperienza fantastica', 'sempre disponibile',
                                      'recommend', 'will buy again', 'very satisfied', 'exceeds expectations']
                    
                    negative_phrases = ['non consiglio', 'non lo ricomprerò', 'mai più', 'spreco di denaro',
                                      'soldi buttati', 'esperienza terribile', 'non tornerò', 'pessima esperienza',
                                      'delusione totale', 'molto deluso', 'completamente insoddisfatto',
                                      'dont recommend', 'never again', 'waste of money', 'terrible experience']
                    
                    text_lower = cleaned_text.lower()
                    pos_phrases_found = sum(1 for phrase in positive_phrases if phrase in text_lower)
                    neg_phrases_found = sum(1 for phrase in negative_phrases if phrase in text_lower)
                    
                    if pos_phrases_found > 0:
                        sentiment_class = 'positive'
                        confidence += pos_phrases_found * 40  # Peso molto alto per frasi complete
                    elif neg_phrases_found > 0:
                        sentiment_class = 'negative'
                        confidence += neg_phrases_found * 40
                    
                    # CRITERIO FINALE: Controllo finale OTTIMIZZATO per questionari (soglia molto bassa)
                    min_confidence = 25  # Soglia ultra-bassa per catturare anche sentiment sottile
                    if confidence < min_confidence and abs(compound) < 0.12:  # Compound più permissivo
                        sentiment_class = 'neutral'
                    
                    # Applica la classificazione finale
                    sentiments[sentiment_class] += 1
                    
                    # Salva esempi per debugging (con score di confidenza)
                    if len(sentiment_examples[sentiment_class]) < 3:
                        example_text = text[:60] + ('...' if len(text) > 60 else '')
                        sentiment_examples[sentiment_class].append(f"{example_text} [conf: {confidence:.0f}]")
                    
                    # Salva score dettagliato per analisi
                    detailed_scores.append({
                        'text': text[:30] + '...' if len(text) > 30 else text,
                        'compound': compound,
                        'positive': positive,
                        'negative': negative,
                        'final_sentiment': sentiment_class,
                        'confidence': confidence
                    })
                    
                except Exception as e:
                    sentiments['neutral'] += 1
            
            total = sum(sentiments.values())
            if total > 0:
                # Log dettagliato con analisi avanzata
                self.log_message(f"📊 {column}: {sentiments['positive']} positivi ({sentiments['positive']/total*100:.1f}%), "
                               f"{sentiments['negative']} negativi ({sentiments['negative']/total*100:.1f}%), "
                               f"{sentiments['neutral']} neutrali ({sentiments['neutral']/total*100:.1f}%)")
                
                # Esempi con score di confidenza
                if sentiment_examples['positive']:
                    self.log_message(f"✅ Esempi positivi rilevati: {sentiment_examples['positive'][:2]}")
                if sentiment_examples['negative']:
                    self.log_message(f"❌ Esempi negativi rilevati: {sentiment_examples['negative'][:2]}")
                if sentiment_examples['neutral'] and len(sentiment_examples['neutral']) > 0:
                    self.log_message(f"🔘 Esempi neutrali: {sentiment_examples['neutral'][:1]}")
                
                # Analisi qualità classificazione
                pos_ratio = sentiments['positive'] / total
                neg_ratio = sentiments['negative'] / total
                neutral_ratio = sentiments['neutral'] / total
                
                # Alert per pattern sospetti
                if neutral_ratio > 0.85:
                    self.log_message(f"⚠️ Alta percentuale di neutrali in '{column}' - possibili testi poco espressivi")
                elif pos_ratio > 0.8:
                    self.log_message(f"🎯 Colonna '{column}' molto positiva - buona qualità dati")
                elif neg_ratio > 0.6:
                    self.log_message(f"🎯 Colonna '{column}' prevalentemente negativa - analisi critica")
                
                # Analisi distribuzione dei punteggi per validazione
                if len(detailed_scores) > 10:
                    avg_compound = sum(score['compound'] for score in detailed_scores) / len(detailed_scores)
                    avg_confidence = sum(score['confidence'] for score in detailed_scores) / len(detailed_scores)
                    self.log_message(f"📈 Score medio compound: {avg_compound:.3f}, Confidenza media: {avg_confidence:.1f}")
                
                # Calculate percentages
                self.sentiment_results[column] = {
                    'positive': sentiments['positive'],
                    'negative': sentiments['negative'],
                    'neutral': sentiments['neutral'],
                    'total': total,
                    'positive_pct': round((sentiments['positive'] / total) * 100, 2),
                    'negative_pct': round((sentiments['negative'] / total) * 100, 2),
                    'neutral_pct': round((sentiments['neutral'] / total) * 100, 2),
                    'avg_compound': round(avg_compound, 3) if len(detailed_scores) > 0 else 0,
                    'avg_confidence': round(avg_confidence, 1) if len(detailed_scores) > 0 else 0
                }
        
        # Generate sentiment charts
        self.generate_sentiment_charts()

    def generate_integer_charts(self):
        """Generates charts showing value counts for numeric columns (supporting float to int conversion)."""
        
        #  CONTROLLO SICUREZZA: Verifica che il frame sia disponibile
        if not hasattr(self, 'scrollable_chart_frame') or self.scrollable_chart_frame is None:
            self.log_message("❌ Errore: frame grafici non disponibile", "ERROR")
            return
        
        # Clear existing charts
        try:
            for widget in self.scrollable_chart_frame.winfo_children():
                widget.destroy()
        except AttributeError as e:
            self.log_message(f"❌ Errore pulizia grafici: {str(e)}", "ERROR")
            return
        
        theme = THEMES[self.current_theme]
        charts_created = 0
        
        self.log_message(f"🔍 Inizio generazione grafici per {len(self.integer_columns)} colonne numeriche")
        
        for idx, column in enumerate(self.integer_columns):
            try:
                # Convert float values to integers and handle NaN
                numeric_data = pd.to_numeric(self.data[column], errors='coerce')
                # Convert to int (this automatically handles float to int conversion)
                integer_data = numeric_data.dropna().astype(int)
                
                if len(integer_data) == 0:
                    self.log_message(f"⚠️ Saltata colonna {column}: nessun dato valido")
                    continue
                
                # Calculate statistics
                mean_value = integer_data.mean()
                value_counts = integer_data.value_counts().sort_index()
                
                # Create frame for this chart
                chart_frame = ttk.Frame(self.scrollable_chart_frame, relief='groove', borderwidth=2)
                chart_frame.pack(fill=tk.X, padx=10, pady=10)
                
                self.log_message(f"📊 Creazione grafico {charts_created + 1}/{len(self.integer_columns)}: {column}")
                
                # Create matplotlib figure (optimized for width)
                fig = Figure(figsize=(10.75, 4), dpi=100, facecolor=theme['chart_bg'])
                ax = fig.add_subplot(111)
                ax.set_facecolor(theme['chart_bg'])
                
                # Create bar chart
                bars = ax.bar(value_counts.index, value_counts.values, 
                             color=theme['accent'], alpha=0.8)
                
                # Add value labels on bars
                for bar in bars:
                    height = bar.get_height()
                    ax.text(bar.get_x() + bar.get_width()/2., height,
                           f'{int(height)}', ha='center', va='bottom',
                           color=theme['text'], fontweight='bold')
                
                ax.set_xlabel('Valore', color=theme['text'])
                ax.set_ylabel('Conteggio', color=theme['text'])
                
                # Title with word wrap and font size 11
                wrapped_title = self.wrap_text(f'{column} (Media: {mean_value:.2f})', 60)
                ax.set_title(wrapped_title, color=theme['text'], fontweight='bold', fontsize=11)
                ax.tick_params(colors=theme['text'])
                ax.grid(True, alpha=0.3, color=theme['text'])
                
                # Ensure integer ticks on x-axis
                ax.set_xticks(value_counts.index)
                
                fig.tight_layout(pad=2.0)
                
                # 🔧 CRITICAL RENDERING APPROACH: Complete figure before widget creation
                # Force matplotlib to complete all rendering operations
                fig.canvas.draw()
                
                # Add to interface
                canvas = FigureCanvasTkAgg(fig, chart_frame)
                canvas.draw()
                canvas_widget = canvas.get_tk_widget()
                canvas_widget.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
                
                # Bind scroll events to matplotlib canvas
                self.bind_matplotlib_scroll(canvas, self.chart_canvas)
                
                # 🔄 SIMPLIFIED RENDERING FIX: Focus on essential updates only
                # Step 1: Complete matplotlib rendering
                canvas.draw()
                canvas.flush_events()
                
                # Step 2: Force tkinter widget updates
                canvas_widget.update()
                canvas_widget.update_idletasks()
                
                # Step 3: Force container updates
                chart_frame.update()
                chart_frame.update_idletasks()
                
                # Step 4: Force parent frame updates
                self.scrollable_chart_frame.update()
                self.scrollable_chart_frame.update_idletasks()
                
                # Step 5: Final root update to ensure all changes are visible
                self.root.update_idletasks()
                
                charts_created += 1
                
            except Exception as e:
                self.log_message(f"❌ Errore creazione grafico per {column}: {str(e)}", "ERROR")
        
        # Log finale del numero di grafici creati
        self.log_message(f"✅ COMPLETATI {charts_created} grafici su {len(self.integer_columns)} colonne")
        
        # 🔄 SIMPLIFIED APPROACH: Focus on essential scroll region updates
        # Force frame update before scroll region update
        self.scrollable_chart_frame.update_idletasks()
        
        # Multiple scroll region updates with progressive delays
        self.update_chart_scroll_region()
        self.root.after(50, self.update_chart_scroll_region)
        self.root.after(150, self.update_chart_scroll_region)  
        self.root.after(300, self.update_chart_scroll_region)

    def update_chart_scroll_region(self):
        """SUPER SIMPLE scroll region update."""
        try:
            if hasattr(self, 'chart_canvas'):
                # Forza aggiornamento completo
                self.scrollable_chart_frame.update_idletasks()
                self.chart_canvas.update_idletasks()
                
                # Calcola dimensioni accurate  
                frame_width = self.scrollable_chart_frame.winfo_reqwidth()
                frame_height = self.scrollable_chart_frame.winfo_reqheight()
                
                bbox = self.chart_canvas.bbox("all")
                
                if bbox and frame_height > 0:
                    # Usa dimensioni maggiori per sicurezza
                    final_width = max(bbox[2] - bbox[0], frame_width, 1200)
                    final_height = max(bbox[3] - bbox[1], frame_height)
                    
                    scroll_region = (0, 0, final_width, final_height)
                    self.chart_canvas.configure(scrollregion=scroll_region)
                    self.log_message(f"📜 Scroll region aggiornata: {scroll_region}")
                    
                    # 🔄 AGGIORNA CANVAS WINDOW
                    if hasattr(self, 'chart_canvas_window'):
                        self.chart_canvas.itemconfig(self.chart_canvas_window, width=frame_width)
                    
                elif frame_height > 0:
                    # Usa dimensioni del frame
                    scroll_region = (0, 0, max(frame_width, 1200), frame_height)
                    self.chart_canvas.configure(scrollregion=scroll_region)
                    self.log_message(f"📜 Scroll region da frame: {scroll_region}")
                    
                    # 🔄 AGGIORNA CANVAS WINDOW
                    if hasattr(self, 'chart_canvas_window'):
                        self.chart_canvas.itemconfig(self.chart_canvas_window, width=frame_width)
                    self.log_message(f"� Scroll region updated: {bbox}")
        except Exception as e:
            self.log_message(f"❌ Errore scroll region: {str(e)}", "ERROR")

    def debug_scroll_region(self):
        """Debug method to analyze scroll region vs content size."""
        try:
            if hasattr(self, 'chart_canvas') and hasattr(self, 'scrollable_chart_frame'):
                # Force all updates
                self.scrollable_chart_frame.update_idletasks()
                self.chart_canvas.update_idletasks()
                
                # Get dimensions
                frame_height = self.scrollable_chart_frame.winfo_reqheight()
                frame_width = self.scrollable_chart_frame.winfo_reqwidth()
                canvas_height = self.chart_canvas.winfo_height()
                bbox = self.chart_canvas.bbox("all")
                
                # Count actual child widgets
                if self.scrollable_chart_frame is not None:
                    children_count = len(self.scrollable_chart_frame.winfo_children())
                else:
                    children_count = 0
                    self.log_message("⚠️ scrollable_chart_frame è None!", "WARNING")
                
                self.log_message("="*50)
                self.log_message("🔍 SCROLL REGION DEBUG REPORT:")
                self.log_message(f"📊 Child widgets in frame: {children_count}")
                self.log_message(f"📐 Frame requested size: {frame_width} x {frame_height}")
                self.log_message(f"📐 Canvas actual size: {self.chart_canvas.winfo_width()} x {canvas_height}")
                
                if bbox:
                    bbox_height = bbox[3] - bbox[1]
                    self.log_message(f"📐 Bbox size: {bbox}")
                    self.log_message(f"📐 Bbox height: {bbox_height}")
                    
                    if bbox_height < frame_height:
                        self.log_message("🚨 PROBLEMA IDENTIFICATO: GRAFICI NASCOSTI!")
                        self.log_message(f"   Bbox height ({bbox_height}) < Frame height ({frame_height})")
                        self.log_message(f"   Differenza: {frame_height - bbox_height} pixel nascosti")
                        
                        # Force a much larger scroll region
                        new_bbox = (0, 0, frame_width, frame_height + 500)
                        self.chart_canvas.configure(scrollregion=new_bbox)
                        self.log_message(f"🔧 FORZATO scroll region: {new_bbox}")
                    else:
                        self.log_message("✅ Scroll region sembra corretto")
                else:
                    self.log_message("❌ NESSUN BBOX - Problema grave!")
                    # Emergency fallback
                    emergency_region = (0, 0, 1000, max(frame_height, 5000))
                    self.chart_canvas.configure(scrollregion=emergency_region)
                    self.log_message(f"🆘 EMERGENCY scroll region: {emergency_region}")
                    
                self.log_message("="*50)
                    
        except Exception as e:
            self.log_message(f"❌ Debug error: {str(e)}", "ERROR")

    def on_tab_changed(self, event):
        """Handle tab change events to update scroll regions - SIMPLIFIED."""
        try:
            selected_tab = self.notebook.select()
            tab_text = self.notebook.tab(selected_tab, "text")
            
            # Only update when switching TO Grafici tab
            if tab_text == "Grafici":
                self.root.after(100, self.update_chart_scroll_region)
                self.root.after(300, self.update_chart_scroll_region)  # Double check
            elif tab_text == "Sentiment Analysis":
                self.root.after(100, self.update_sentiment_scroll_region)
        except Exception as e:
            self.log_message(f"❌ Errore cambio tab: {str(e)}", "ERROR")

    def update_sentiment_scroll_region(self):
        """Updates the scroll region for the sentiment canvas."""
        try:
            if hasattr(self, 'sentiment_canvas'):
                self.sentiment_scrollable_frame.update_idletasks()
                self.sentiment_canvas.configure(scrollregion=self.sentiment_canvas.bbox("all"))
                self.sentiment_canvas.update()
        except Exception as e:
            self.log_message(f"❌ Errore aggiornamento sentiment scroll: {str(e)}", "ERROR")

    def generate_sentiment_charts(self):
        """Generates larger, more readable charts for sentiment analysis results in scrollable area."""
        
        # 🔒 CONTROLLO SICUREZZA: Verifica che il frame sentiment esista
        if not hasattr(self, 'sentiment_scrollable_frame') or self.sentiment_scrollable_frame is None:
            self.log_message("❌ Errore: sentiment_scrollable_frame non disponibile", "ERROR")
            return
        
        # Clear existing widgets
        try:
            for widget in self.sentiment_scrollable_frame.winfo_children():
                widget.destroy()
        except AttributeError as e:
            self.log_message(f"❌ Errore pulizia sentiment: {str(e)}", "ERROR")
            return
        
        if not self.sentiment_results:
            ttk.Label(self.sentiment_scrollable_frame, text="Nessun risultato sentiment da visualizzare").pack(pady=20)
            return
        
        theme = THEMES[self.current_theme]
        
        # Create overall sentiment summary chart (optimized for width)
        summary_frame = ttk.Frame(self.sentiment_scrollable_frame, relief='groove', borderwidth=2)
        summary_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Label(summary_frame, text="📊 Riepilogo Sentiment Complessivo", 
                 style='Title.TLabel', foreground=theme['accent']).pack(pady=10)
        
        fig_summary = Figure(figsize=(10.75, 5), dpi=100, facecolor=theme['chart_bg'])  # Ottimizzato width
        
        # Single bar chart for all columns (no pie chart)
        ax1 = fig_summary.add_subplot(111)  # Solo un subplot invece di 211
        ax1.set_facecolor(theme['chart_bg'])
        
        columns = list(self.sentiment_results.keys())
        positive_values = [self.sentiment_results[col]['positive_pct'] for col in columns]
        negative_values = [self.sentiment_results[col]['negative_pct'] for col in columns]
        neutral_values = [self.sentiment_results[col]['neutral_pct'] for col in columns]
        
        x = np.arange(len(columns))
        width = 0.25
        
        bars1 = ax1.bar(x - width, positive_values, width, label='Positivi', color='#2ecc71', alpha=0.8, edgecolor='white', linewidth=1)
        bars2 = ax1.bar(x, negative_values, width, label='Negativi', color='#e74c3c', alpha=0.8, edgecolor='white', linewidth=1)
        bars3 = ax1.bar(x + width, neutral_values, width, label='Neutrali', color='#95a5a6', alpha=0.8, edgecolor='white', linewidth=1)
        
        ax1.set_xlabel('Colonne', color=theme['text'], fontsize=12, fontweight='bold')
        ax1.set_ylabel('Percentuale (%)', color=theme['text'], fontsize=12, fontweight='bold')
        # Title with word wrap
        wrapped_title = self.wrap_text('Analisi Sentiment per Colonna', 50)
        ax1.set_title(wrapped_title, color=theme['text'], fontsize=11, fontweight='bold', pad=20)
        ax1.set_xticks(x)
        ax1.set_xticklabels(columns, rotation=45, ha='right', fontsize=11)
        ax1.legend(fontsize=11, framealpha=0.9)
        ax1.tick_params(colors=theme['text'], labelsize=10)
        ax1.grid(True, alpha=0.3, color=theme['text'])
        ax1.set_ylim(0, 100)
        
        # Add percentage labels on bars
        for bars in [bars1, bars2, bars3]:
            for bar in bars:
                height = bar.get_height()
                if height > 2:  # Only show label if bar is high enough
                    ax1.text(bar.get_x() + bar.get_width()/2., height + 1,
                           f'{height:.1f}%', ha='center', va='bottom',
                           color=theme['text'], fontsize=9, fontweight='bold')
        
        fig_summary.tight_layout(pad=1.5)  # Padding ottimizzato
        
        # Add to interface
        canvas_summary = FigureCanvasTkAgg(fig_summary, summary_frame)
        canvas_summary.draw()
        summary_widget = canvas_summary.get_tk_widget()
        summary_widget.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
        
        # Bind scroll events to matplotlib canvas for summary chart
        self.bind_matplotlib_scroll(canvas_summary, self.sentiment_canvas)
        
        # 🔄 ENHANCED RENDERING: Force proper visualization for summary chart
        canvas_summary.draw_idle()
        canvas_summary.flush_events()
        summary_widget.update()
        summary_widget.update_idletasks()
        
        # Additional updates after delay
        self.root.after(10, lambda: summary_widget.update())
        self.root.after(25, lambda: summary_widget.update_idletasks())
        
        # Individual column charts (larger and more detailed)
        for idx, (column, results) in enumerate(self.sentiment_results.items()):
            # Create frame for individual column
            column_frame = ttk.Frame(self.sentiment_scrollable_frame, relief='groove', borderwidth=2)
            column_frame.pack(fill=tk.X, padx=10, pady=15)
            
            # Stats summary
            stats_text = f"Totale testi analizzati: {results['total']} • " \
                        f"Positivi: {results['positive']} ({results['positive_pct']}%) • " \
                        f"Negativi: {results['negative']} ({results['negative_pct']}%) • " \
                        f"Neutrali: {results['neutral']} ({results['neutral_pct']}%)"
            ttk.Label(column_frame, text=stats_text, foreground=theme['fg']).pack(pady=2)
            
            # Create detailed chart for this column (optimized for width)
            fig_detail = Figure(figsize=(8, 3.5), dpi=100, facecolor=theme['chart_bg'])  # Ottimizzato per width
            ax = fig_detail.add_subplot(111)
            ax.set_facecolor(theme['chart_bg'])
            
            # Horizontal bar chart for better readability
            categories = ['Positivi', 'Negativi', 'Neutrali']
            values = [results['positive_pct'], results['negative_pct'], results['neutral_pct']]
            colors = ['#2ecc71', '#e74c3c', '#95a5a6']
            
            bars = ax.barh(categories, values, color=colors, alpha=0.8, edgecolor='white', linewidth=2, height=0.6)
            
            # Add value labels
            for i, (bar, value) in enumerate(zip(bars, values)):
                width = bar.get_width()
                ax.text(width + 1, bar.get_y() + bar.get_height()/2, 
                       f'{value:.1f}% ({[results["positive"], results["negative"], results["neutral"]][i]} testi)',
                       ha='left', va='center', color=theme['text'], fontsize=11, fontweight='bold')
            
            ax.set_xlabel('Percentuale (%)', color=theme['text'], fontsize=12, fontweight='bold')
            # Title with word wrap for long column names
            wrapped_title = self.wrap_text(f'{column}', 40)
            ax.set_title(wrapped_title, color=theme['text'], fontsize=11, fontweight='bold')
            ax.tick_params(colors=theme['text'], labelsize=11)
            ax.grid(True, alpha=0.3, color=theme['text'], axis='x')
            ax.set_xlim(0, max(values) + 15)
            
            # Invert y-axis to show positive at top
            ax.invert_yaxis()
            
            fig_detail.tight_layout(pad=1.5)  # Padding ottimizzato
            
            # Add to interface
            canvas_detail = FigureCanvasTkAgg(fig_detail, column_frame)
            canvas_detail.draw()
            detail_widget = canvas_detail.get_tk_widget()
            detail_widget.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)
            
            # Bind scroll events to matplotlib canvas for detail chart
            self.bind_matplotlib_scroll(canvas_detail, self.sentiment_canvas)
            
            # 🔄 ENHANCED RENDERING: Force proper visualization for detail chart
            canvas_detail.draw_idle()
            canvas_detail.flush_events()
            detail_widget.update()
            detail_widget.update_idletasks()
            
            # Additional updates after delay
            self.root.after(10, lambda w=detail_widget: w.update())
            self.root.after(25, lambda w=detail_widget: w.update_idletasks())
        
        # 🔄 ENHANCED SCROLL REGION: Update scroll region after adding all charts
        if hasattr(self, 'sentiment_canvas') and self.sentiment_canvas is not None:
            self.sentiment_scrollable_frame.update_idletasks()
            
            # Progressive scroll region updates with delays
            def update_sentiment_scroll():
                if hasattr(self, 'sentiment_canvas') and self.sentiment_canvas:
                    self.sentiment_canvas.configure(scrollregion=self.sentiment_canvas.bbox("all"))
                    self.sentiment_canvas.update()
                    self.sentiment_canvas.update_idletasks()
            
            # Multiple attempts to ensure proper scroll region
            update_sentiment_scroll()  # Immediate
            self.root.after(50, update_sentiment_scroll)
            self.root.after(150, update_sentiment_scroll)
            self.root.after(300, update_sentiment_scroll)

    def update_summary(self):
        """Updates the summary statistics."""
        
        # 🔒 CONTROLLO SICUREZZA: Verifica che stats_content esista
        if not hasattr(self, 'stats_content') or self.stats_content is None:
            return
        
        # Clear existing content
        try:
            for widget in self.stats_content.winfo_children():
                widget.destroy()
        except AttributeError:
            # Se fallisce, continua senza distruggere i widget
            pass
        
        if self.data is None:
            return
        
        # General statistics
        stats_list = [
            ("File caricato", os.path.basename(self.filename) if self.filename else "N/A"),
            ("Totale righe", f"{len(self.data):,}"),
            ("Totale colonne", f"{len(self.data.columns)}"),
            ("Colonne di testo", f"{len(self.text_columns)}"),
            ("Colonne numeriche", f"{len(self.numeric_columns)}"),
            ("Colonne intere", f"{len(self.integer_columns)}"),
        ]
        
        if self.sentiment_results:
            total_analyzed = sum(result['total'] for result in self.sentiment_results.values())
            avg_positive = sum(result['positive_pct'] for result in self.sentiment_results.values()) / len(self.sentiment_results)
            stats_list.extend([
                ("", ""),
                ("SENTIMENT ANALYSIS", ""),
                ("Testi analizzati", f"{total_analyzed:,}"),
                ("Positività media", f"{avg_positive:.1f}%"),
            ])
        
        row = 0
        for label, value in stats_list:
            if label == "":
                row += 1
                continue
            elif label == "SENTIMENT ANALYSIS":
                ttk.Label(self.stats_content, text=label, font=('Segoe UI', 10, 'bold')).grid(
                    row=row, column=0, columnspan=2, sticky="w", padx=5, pady=5)
            else:
                ttk.Label(self.stats_content, text=label + ":", font=('Segoe UI', 10)).grid(
                    row=row, column=0, sticky="w", padx=5, pady=2)
                ttk.Label(self.stats_content, text=value, font=('Segoe UI', 10, 'bold')).grid(
                    row=row, column=1, sticky="e", padx=5, pady=2)
            row += 1

    def export_results(self):
        """Exports all analysis results to Excel file with separate sheets for each section."""
        if self.data is None:
            messagebox.showinfo("Nessun dato", "Nessun dato da esportare.")
            return

        filename = filedialog.asksaveasfilename(
            title="Esporta risultati",
            defaultextension=".xlsx",
            filetypes=[("File Excel", "*.xlsx"), ("File CSV", "*.csv")]
        )

        if not filename:
            return

        try:
            ext = os.path.splitext(filename)[1].lower()
            
            if ext == '.xlsx':
                with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                    self.log_message("📤 Inizio esportazione dati in Excel...")
                    
                    # 📋 FOGLIO 1: Dati Originali - GESTIONE MIGLIORATA VALORI NULLI
                    # Sostituisci i valori nulli con stringhe descrittive
                    cleaned_data = self.data.copy()
                    for col in cleaned_data.columns:
                        if cleaned_data[col].dtype == 'object':  # Colonne di testo
                            cleaned_data[col] = cleaned_data[col].fillna('[VALORE MANCANTE]')
                        else:  # Colonne numeriche
                            cleaned_data[col] = cleaned_data[col].fillna('N/A')
                    
                    cleaned_data.to_excel(writer, sheet_name='1. Dati Originali', index=False)
                    self.log_message("✅ Esportati dati originali (valori nulli gestiti)")
                    
                    # 📊 FOGLIO 2: Grafici - Statistiche MIGLIORATE con gestione errori
                    if self.integer_columns:
                        integer_stats = []
                        for col in self.integer_columns:
                            try:
                                numeric_data = pd.to_numeric(self.data[col], errors='coerce').dropna().astype(int)
                                if len(numeric_data) > 0:
                                    # Calcola statistiche con gestione errori migliorata
                                    mode_val = numeric_data.mode()
                                    stats = {
                                        'Colonna': col,
                                        'Count': len(numeric_data),
                                        'Media': round(numeric_data.mean(), 2) if len(numeric_data) > 0 else 'N/A',
                                        'Mediana': round(numeric_data.median(), 2) if len(numeric_data) > 0 else 'N/A',
                                        'Moda': mode_val.iloc[0] if len(mode_val) > 0 else 'Nessuna moda',
                                        'Deviazione Standard': round(numeric_data.std(), 2) if len(numeric_data) > 1 else 'N/A',
                                        'Minimo': numeric_data.min(),
                                        'Massimo': numeric_data.max(),
                                        'Q1 (25%)': round(numeric_data.quantile(0.25), 2),
                                        'Q3 (75%)': round(numeric_data.quantile(0.75), 2),
                                        'Valori Unici': numeric_data.nunique(),
                                        'Valori Nulli Originali': self.data[col].isnull().sum(),
                                        'Percentuale Completezza': f"{((len(self.data) - self.data[col].isnull().sum()) / len(self.data) * 100):.1f}%"
                                    }
                                    integer_stats.append(stats)
                                else:
                                    # Aggiungi riga anche per colonne senza dati validi
                                    integer_stats.append({
                                        'Colonna': col,
                                        'Count': 0,
                                        'Media': 'Nessun dato valido',
                                        'Mediana': 'Nessun dato valido',
                                        'Moda': 'Nessun dato valido',
                                        'Deviazione Standard': 'Nessun dato valido',
                                        'Minimo': 'Nessun dato valido',
                                        'Massimo': 'Nessun dato valido',
                                        'Q1 (25%)': 'Nessun dato valido',
                                        'Q3 (75%)': 'Nessun dato valido',
                                        'Valori Unici': 0,
                                        'Valori Nulli Originali': len(self.data),
                                        'Percentuale Completezza': '0%'
                                    })
                            except Exception as e:
                                self.log_message(f"⚠️ Errore statistiche per {col}: {str(e)}")
                                # Aggiungi riga di errore invece di saltare
                                integer_stats.append({
                                    'Colonna': col,
                                    'Count': f'ERRORE: {str(e)[:30]}...',
                                    'Media': 'Errore calcolo',
                                    'Mediana': 'Errore calcolo',
                                    'Moda': 'Errore calcolo',
                                    'Deviazione Standard': 'Errore calcolo',
                                    'Minimo': 'Errore calcolo',
                                    'Massimo': 'Errore calcolo',
                                    'Q1 (25%)': 'Errore calcolo',
                                    'Q3 (75%)': 'Errore calcolo',
                                    'Valori Unici': 'Errore calcolo',
                                    'Valori Nulli Originali': 'Errore calcolo',
                                    'Percentuale Completezza': 'Errore calcolo'
                                })
                        
                        if integer_stats:
                            integer_df = pd.DataFrame(integer_stats)
                            integer_df.to_excel(writer, sheet_name='2. Grafici - Statistiche', index=False)
                            self.log_message("✅ Esportate statistiche grafici numerici (con gestione errori)")
                    
                    # 📈 FOGLIO 3: Sentiment Analysis - Risultati Complessivi MIGLIORATI
                    if self.sentiment_results:
                        sentiment_df = pd.DataFrame([
                            {
                                'Colonna': col,
                                'Positivi': results['positive'],
                                'Negativi': results['negative'],
                                'Neutrali': results['neutral'],
                                'Totale Analizzati': results['total'],
                                'Positivi (%)': round(results['positive_pct'], 2),
                                'Negativi (%)': round(results['negative_pct'], 2),
                                'Neutrali (%)': round(results['neutral_pct'], 2),
                                'Score Compound Medio': round(results.get('avg_compound', 0), 3),
                                'Confidenza Media': round(results.get('avg_confidence', 0), 1) if results.get('avg_confidence') is not None else 'N/A'
                            }
                            for col, results in self.sentiment_results.items()
                        ])
                        sentiment_df.to_excel(writer, sheet_name='3. Sentiment - Riepilogo', index=False)
                        self.log_message("✅ Esportati risultati sentiment (migliorati)")
                        
                        # 📝 FOGLIO 4: Sentiment Analysis - Dettagli per Colonna
                        detailed_sentiment = []
                        for col, results in self.sentiment_results.items():
                            # Aggiungi esempi se disponibili
                            positive_examples = results.get('positive_examples', [])[:3]  # Primi 3 esempi
                            negative_examples = results.get('negative_examples', [])[:3]
                            neutral_examples = results.get('neutral_examples', [])[:3]
                            
                            detailed_sentiment.append({
                                'Colonna': col,
                                'Categoria': 'RIEPILOGO',
                                'Positivi': results['positive'],
                                'Negativi': results['negative'],
                                'Neutrali': results['neutral'],
                                'Esempi Positivi': ' | '.join(positive_examples) if positive_examples else '',
                                'Esempi Negativi': ' | '.join(negative_examples) if negative_examples else '',
                                'Esempi Neutrali': ' | '.join(neutral_examples) if neutral_examples else ''
                            })
                        
                        if detailed_sentiment:
                            detailed_df = pd.DataFrame(detailed_sentiment)
                            detailed_df.to_excel(writer, sheet_name='4. Sentiment - Dettagli', index=False)
                            self.log_message("✅ Esportati dettagli sentiment")
                    
                    # 📋 FOGLIO 5: Riepilogo - Analisi Colonne e Statistiche Generali
                    summary_data = []
                    
                    # Statistiche generali del dataset
                    summary_data.append({
                        'Sezione': 'DATASET GENERALE',
                        'Descrizione': 'Numero totale di righe',
                        'Valore': len(self.data),
                        'Note': f'Dataset caricato: {getattr(self, "current_file", "N/A")}'
                    })
                    
                    summary_data.append({
                        'Sezione': 'DATASET GENERALE',
                        'Descrizione': 'Numero totale di colonne',
                        'Valore': len(self.data.columns),
                        'Note': ''
                    })
                    
                    # Analisi per tipo di colonna
                    summary_data.append({
                        'Sezione': 'TIPI DI COLONNE',
                        'Descrizione': 'Colonne di testo',
                        'Valore': len(self.text_columns),
                        'Note': f'Colonne: {", ".join(self.text_columns[:3])}{"..." if len(self.text_columns) > 3 else ""}'
                    })
                    
                    summary_data.append({
                        'Sezione': 'TIPI DI COLONNE',
                        'Descrizione': 'Colonne numeriche intere',
                        'Valore': len(self.integer_columns),
                        'Note': f'Colonne: {", ".join(self.integer_columns[:3])}{"..." if len(self.integer_columns) > 3 else ""}'
                    })
                    
                    summary_data.append({
                        'Sezione': 'TIPI DI COLONNE',
                        'Descrizione': 'Colonne numeriche decimali',
                        'Valore': len(self.numeric_columns),
                        'Note': f'Colonne: {", ".join(self.numeric_columns[:3])}{"..." if len(self.numeric_columns) > 3 else ""}'
                    })
                    
                    # Sentiment analysis summary
                    if self.sentiment_results:
                        total_analyzed = sum(result['total'] for result in self.sentiment_results.values())
                        avg_positive = sum(result['positive_pct'] for result in self.sentiment_results.values()) / len(self.sentiment_results)
                        avg_negative = sum(result['negative_pct'] for result in self.sentiment_results.values()) / len(self.sentiment_results)
                        avg_neutral = sum(result['neutral_pct'] for result in self.sentiment_results.values()) / len(self.sentiment_results)
                        
                        summary_data.extend([
                            {
                                'Sezione': 'SENTIMENT ANALYSIS',
                                'Descrizione': 'Colonne analizzate',
                                'Valore': len(self.sentiment_results),
                                'Note': f'Totale testi analizzati: {total_analyzed}'
                            },
                            {
                                'Sezione': 'SENTIMENT ANALYSIS',
                                'Descrizione': 'Media sentiment positivo (%)',
                                'Valore': round(avg_positive, 2),
                                'Note': 'Media su tutte le colonne analizzate'
                            },
                            {
                                'Sezione': 'SENTIMENT ANALYSIS',
                                'Descrizione': 'Media sentiment negativo (%)',
                                'Valore': round(avg_negative, 2),
                                'Note': 'Media su tutte le colonne analizzate'
                            },
                            {
                                'Sezione': 'SENTIMENT ANALYSIS',
                                'Descrizione': 'Media sentiment neutro (%)',
                                'Valore': round(avg_neutral, 2),
                                'Note': 'Media su tutte le colonne analizzate'
                            }
                        ])
                    
                    # Esporta il riepilogo
                    summary_df = pd.DataFrame(summary_data)
                    summary_df.to_excel(writer, sheet_name='5. Riepilogo Generale', index=False)
                    self.log_message("✅ Esportato riepilogo generale")
                    
                    # 📊 FOGLIO 6: Mappa Colonne (per riferimento)
                    columns_map = []
                    for col in self.data.columns:
                        col_type = 'Testo' if col in self.text_columns else \
                                  'Intero' if col in self.integer_columns else \
                                  'Numerico' if col in self.numeric_columns else 'Altro'
                        
                        # Calcola statistiche base per ogni colonna
                        non_null_count = self.data[col].count()
                        null_count = len(self.data) - non_null_count
                        unique_count = self.data[col].nunique()
                        
                        columns_map.append({
                            'Colonna': col,
                            'Tipo': col_type,
                            'Valori Non Nulli': non_null_count,
                            'Valori Nulli': null_count,
                            'Valori Unici': unique_count,
                            'Campione Valori': str(self.data[col].dropna().iloc[0] if non_null_count > 0 else 'N/A')[:50]
                        })
                    
                    columns_df = pd.DataFrame(columns_map)
                    columns_df.to_excel(writer, sheet_name='6. Mappa Colonne', index=False)
                    self.log_message("✅ Esportata mappa colonne")
                    
            else:  # CSV - Export con gestione valori nulli migliorata
                # Per CSV, pulisci i valori nulli prima dell'esportazione
                cleaned_data = self.data.copy()
                for col in cleaned_data.columns:
                    if cleaned_data[col].dtype == 'object':  # Colonne di testo
                        cleaned_data[col] = cleaned_data[col].fillna('[VALORE MANCANTE]')
                    else:  # Colonne numeriche
                        cleaned_data[col] = cleaned_data[col].fillna('N/A')
                
                cleaned_data.to_csv(filename, index=False)
                self.log_message("✅ Dati esportati in CSV (valori nulli gestiti)")
            
            messagebox.showinfo("Export completato", 
                              f"Risultati esportati con successo!\n\n"
                              f"File: {os.path.basename(filename)}\n"
                              f"Posizione: {filename}\n\n"
                              f"✅ Valori nulli gestiti automaticamente\n"
                              f"🔧 Statistiche migliorate con gestione errori\n"
                              f"{'📊 Fogli creati: 6 (Dati, Grafici, Sentiment x2, Riepilogo, Colonne)' if ext == '.xlsx' else '📄 Formato: CSV (solo dati originali)'}")
            self.log_message(f"📤 Export completato: {os.path.basename(filename)} - Valori nulli gestiti")
            
        except Exception as e:
            messagebox.showerror("Errore export", f"Errore durante l'esportazione:\n{str(e)}")
            self.log_message(f"❌ Errore export: {str(e)}", "ERROR")

    def clear_results(self):
        """Clears all analysis results."""
        self.data = None
        self.text_columns = []
        self.numeric_columns = []
        self.integer_columns = []
        self.sentiment_results = {}
        self.filename = None
        
        # Clear preview
        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)
        
        # Clear charts
        if hasattr(self, 'scrollable_chart_frame') and self.scrollable_chart_frame is not None:
            for widget in self.scrollable_chart_frame.winfo_children():
                widget.destroy()
        
        if hasattr(self, 'sentiment_charts_frame') and self.sentiment_charts_frame is not None:
            for widget in self.sentiment_charts_frame.winfo_children():
                widget.destroy()
        
        # Clear summary
        if hasattr(self, 'stats_content') and self.stats_content is not None:
            for widget in self.stats_content.winfo_children():
                widget.destroy()
        
        # Reset UI
        self.btn_analyze.config(state=tk.DISABLED)
        self.btn_export.config(state=tk.DISABLED)
        self.preview_label.config(text="Nessun file caricato")
        self.update_status()
        
        self.log_message("🧹 Risultati puliti")

    def log_message(self, message: str, level: str = "INFO"):
        """Adds a message to the log (console only since UI log was removed)."""
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        formatted_message = f"[{timestamp}] {level}: {message}"
        
        # Log to console instead of UI
        print(formatted_message)
        
        # Update interface
        self.root.update_idletasks()

    def start_progress(self):
        """Starts the progress indicator."""
        self.progress.start()
        self.analysis_running = True

    def stop_progress(self):
        """Stops the progress indicator."""
        self.progress.stop()
        self.analysis_running = False

    def run_in_thread(self, target_func, *args, **kwargs):
        """Executes a function in a separate thread."""
        if self.analysis_running:
            messagebox.showwarning("Attenzione", "Un'operazione è già in corso")
            return
        
        def worker():
            try:
                self.start_progress()
                result = target_func(*args, **kwargs)
                self.message_queue.put(('success', result))
            except Exception as e:
                self.message_queue.put(('error', str(e)))
            finally:
                self.stop_progress()
        
        thread = threading.Thread(target=worker, daemon=True)
        thread.start()

    def process_queue(self):
        """Processes messages from worker threads."""
        try:
            while True:
                msg_type, msg_data = self.message_queue.get_nowait()
                
                if msg_type == 'error':
                    messagebox.showerror("Errore", f"Operazione fallita:\n{msg_data}")
                    self.log_message(f"ERROR: {msg_data}", "ERROR")
                elif msg_type == 'success':
                    if msg_data:
                        self.log_message("Operazione completata con successo")
                
        except queue.Empty:
            pass
        
        # Reschedule polling
        self.root.after(100, self.process_queue)

    def show_about(self):
        """Shows the about dialog."""
        about_text = """Smart Data Analyzer Pro v1.0

Un'applicazione moderna per l'analisi intelligente di dati CSV/Excel.

Funzionalità:
• Caricamento automatico file CSV/Excel
• Riconoscimento automatico tipi colonne
• Sentiment Analysis automatica su colonne di testo
• Grafici automatici per valori interi
• Visualizzazioni interattive
• Esportazione risultati

© 2024 Smart Data Solutions"""
        messagebox.showinfo("Info", about_text)

    def on_close(self):
        """Handles application close event."""
        if self.analysis_running:
            if messagebox.askokcancel("Chiudi", "Un'analisi è in corso. Vuoi chiudere comunque?"):
                self.root.destroy()
        else:
            self.root.destroy()

    def run(self):
        """Starts the GUI main loop."""
        self.root.mainloop()


def main():
    """Main function to start the application."""
    try:
        app = SmartDataAnalyzer()
        app.run()
    except Exception as e:
        messagebox.showerror("Errore Critico", f"Errore nell'avvio dell'applicazione:\n{e}")


if __name__ == "__main__":
    main()