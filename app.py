import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
from pathlib import Path
import mailbox
from email.message import EmailMessage
from email.utils import formatdate, make_msgid, parsedate_to_datetime
import subprocess
import email

# Check for required library
try:
    import win32com.client
    HAS_OUTLOOK = True
except ImportError:
    HAS_OUTLOOK = False

class EmailConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Email Converter - PST ⇄ MBOX")
        self.root.geometry("750x600")
        self.root.resizable(False, False)
        
        self.bg_color = "#f0f0f0"
        self.primary_color = "#667eea"
        self.root.configure(bg=self.bg_color)
        
        self.selected_file = None
        self.output_file = None
        self.conversion_mode = tk.StringVar(value="pst_to_mbox")
        
        self.create_widgets()
        
    def create_widgets(self):
        # Title
        title_frame = tk.Frame(self.root, bg=self.bg_color)
        title_frame.pack(pady=20)
        
        tk.Label(
            title_frame,
            text="📧 Email Converter",
            font=("Arial", 22, "bold"),
            bg=self.bg_color,
            fg="#333"
        ).pack()
        
        tk.Label(
            title_frame,
            text="Convert between PST and MBOX formats",
            font=("Arial", 10),
            bg=self.bg_color,
            fg="#666"
        ).pack()
        
        # Conversion mode selection
        mode_frame = tk.LabelFrame(
            self.root,
            text="Select Conversion Type",
            font=("Arial", 11, "bold"),
            bg=self.bg_color,
            fg="#333",
            padx=20,
            pady=15
        )
        mode_frame.pack(padx=30, pady=10, fill="x")
        
        tk.Radiobutton(
            mode_frame,
            text="📤 PST to MBOX (Outlook → Thunderbird)",
            variable=self.conversion_mode,
            value="pst_to_mbox",
            font=("Arial", 10),
            bg=self.bg_color,
            command=self.update_mode
        ).pack(anchor="w", pady=5)
        
        tk.Radiobutton(
            mode_frame,
            text="📥 MBOX to PST (Thunderbird → Outlook)",
            variable=self.conversion_mode,
            value="mbox_to_pst",
            font=("Arial", 10),
            bg=self.bg_color,
            command=self.update_mode
        ).pack(anchor="w", pady=5)
        
        # File selection
        file_frame = tk.LabelFrame(
            self.root,
            text="Step 1: Select Input File",
            font=("Arial", 11, "bold"),
            bg=self.bg_color,
            fg="#333",
            padx=20,
            pady=20
        )
        file_frame.pack(padx=30, pady=10, fill="x")
        
        self.file_label = tk.Label(
            file_frame,
            text="No file selected",
            font=("Arial", 9),
            bg=self.bg_color,
            fg="#666",
            wraplength=650
        )
        self.file_label.pack(pady=5)
        
        self.browse_btn = tk.Button(
            file_frame,
            text="Browse for PST File",
            command=self.browse_file,
            bg=self.primary_color,
            fg="white",
            font=("Arial", 10, "bold"),
            padx=20,
            pady=10,
            relief="flat",
            cursor="hand2"
        )
        self.browse_btn.pack(pady=10)
        
        # Progress
        progress_frame = tk.LabelFrame(
            self.root,
            text="Step 2: Conversion Progress",
            font=("Arial", 11, "bold"),
            bg=self.bg_color,
            fg="#333",
            padx=20,
            pady=20
        )
        progress_frame.pack(padx=30, pady=10, fill="x")
        
        self.status_label = tk.Label(
            progress_frame,
            text="Select a conversion type and input file",
            font=("Arial", 10, "bold"),
            bg=self.bg_color,
            fg="#667eea"
        )
        self.status_label.pack(pady=5)
        
        self.progress_bar = ttk.Progressbar(
            progress_frame,
            mode='determinate',
            length=650,
            maximum=100
        )
        self.progress_bar.pack(pady=10)
        
        self.detail_label = tk.Label(
            progress_frame,
            text="Waiting to start...",
            font=("Arial", 9),
            bg=self.bg_color,
            fg="#666"
        )
        self.detail_label.pack(pady=5)
        
        # Convert button
        self.convert_btn = tk.Button(
            self.root,
            text="▶ Start Conversion",
            command=self.start_conversion,
            bg=self.primary_color,
            fg="white",
            font=("Arial", 13, "bold"),
            padx=40,
            pady=15,
            relief="flat",
            cursor="hand2",
            state="disabled"
        )
        self.convert_btn.pack(pady=20)
        
        # Result frame
        self.result_frame = tk.Frame(self.root, bg=self.bg_color)
        
        if not HAS_OUTLOOK:
            tk.Label(
                self.root,
                text="⚠️ pywin32 not installed! Run: pip install pywin32",
                font=("Arial", 9, "bold"),
                bg="#fff3cd",
                fg="#856404",
                pady=5
            ).pack(fill="x")
    
    def update_mode(self):
        mode = self.conversion_mode.get()
        if mode == "pst_to_mbox":
            self.browse_btn.config(text="Browse for PST File")
            self.status_label.config(text="Ready to convert PST to MBOX")
        else:
            self.browse_btn.config(text="Browse for MBOX File")
            self.status_label.config(text="Ready to convert MBOX to PST")
        
        self.selected_file = None
        self.file_label.config(text="No file selected")
        self.convert_btn.config(state="disabled")
    
    def browse_file(self):
        mode = self.conversion_mode.get()
        
        if mode == "pst_to_mbox":
            filename = filedialog.askopenfilename(
                title="Select PST File",
                filetypes=[("PST Files", "*.pst"), ("All Files", "*.*")]
            )
        else:
            filename = filedialog.askopenfilename(
                title="Select MBOX File",
                filetypes=[("MBOX Files", "*.mbox"), ("All Files", "*.*")]
            )
        
        if filename:
            self.selected_file = filename
            file_size = os.path.getsize(filename) / (1024 * 1024)
            self.file_label.config(
                text=f"✓ Selected: {os.path.basename(filename)}\nSize: {file_size:.2f} MB"
            )
            self.convert_btn.config(state="normal")
            self.status_label.config(text="Ready! Click 'Start Conversion'")
    
    def start_conversion(self):
        if not self.selected_file:
            return
        
        mode = self.conversion_mode.get()
        
        if mode == "pst_to_mbox":
            if not HAS_OUTLOOK:
                messagebox.showerror("Error", "pywin32 is required for PST conversion.\nRun: pip install pywin32")
                return
            self.pst_to_mbox()
        else:
            if not HAS_OUTLOOK:
                messagebox.showerror("Error", "pywin32 is required for PST creation.\nRun: pip install pywin32")
                return
            self.mbox_to_pst()
    
    def pst_to_mbox(self):
        """Convert PST to MBOX"""
        output_file = filedialog.asksaveasfilename(
            title="Save MBOX file as",
            defaultextension=".mbox",
            initialfile=Path(self.selected_file).stem + ".mbox",
            filetypes=[("MBOX Files", "*.mbox")]
        )
        
        if not output_file:
            return
        
        self.output_file = output_file
        self.convert_btn.config(state="disabled", text="Converting...", bg="#999")
        self.root.update()
        
        try:
            self.update_ui("Initializing Outlook...", 5)
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            
            self.update_ui("Loading PST file...", 10)
            outlook.AddStore(self.selected_file)
            
            import time
            time.sleep(2)
            
            self.update_ui("Finding PST store...", 15)
            pst_filename = Path(self.selected_file).stem.lower()
            pst_store = None
            
            for i in range(1, outlook.Folders.Count + 1):
                store = outlook.Folders.Item(i)
                if pst_filename in store.Name.lower():
                    pst_store = store
                    break
            
            if not pst_store:
                pst_store = outlook.Folders.Item(outlook.Folders.Count)
            
            self.update_ui("Counting messages...", 20)
            total = self.count_all_messages(pst_store)
            
            if total == 0:
                raise Exception("No emails found in PST file")
            
            self.update_ui(f"Found {total} messages. Converting...", 25)
            
            mbox = mailbox.mbox(output_file)
            self.processed = 0
            self.total = total
            
            self.process_pst_folders(pst_store, mbox)
            
            mbox.close()
            
            try:
                outlook.RemoveStore(pst_store)
            except:
                pass
            
            self.show_success(self.processed, "MBOX")
            
        except Exception as e:
            self.show_error(str(e))
    
    def mbox_to_pst(self):
        """Convert MBOX to PST"""
        output_file = filedialog.asksaveasfilename(
            title="Save PST file as",
            defaultextension=".pst",
            initialfile=Path(self.selected_file).stem + ".pst",
            filetypes=[("PST Files", "*.pst")]
        )
        
        if not output_file:
            return
        
        self.output_file = output_file
        self.convert_btn.config(state="disabled", text="Converting...", bg="#999")
        self.root.update()
        
        try:
            self.update_ui("Initializing Outlook...", 5)
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            
            self.update_ui("Creating new PST file...", 10)
            outlook.AddStore(output_file)
            
            import time
            time.sleep(2)
            
            # Find the newly created PST
            new_pst = outlook.Folders.Item(outlook.Folders.Count)
            
            self.update_ui("Reading MBOX file...", 15)
            mbox = mailbox.mbox(self.selected_file)
            
            total = len(mbox)
            if total == 0:
                raise Exception("No emails found in MBOX file")
            
            self.update_ui(f"Found {total} messages. Converting...", 20)
            
            self.processed = 0
            self.total = total
            
            # Get or create Inbox folder
            inbox = new_pst.Folders.Item(1) if new_pst.Folders.Count > 0 else new_pst
            
            for msg in mbox:
                try:
                    # Create new mail item
                    mail = outlook.CreateItem(0)  # olMailItem
                    
                    # Set subject
                    mail.Subject = msg.get('Subject', '(No Subject)')
                    
                    # Set body
                    if msg.is_multipart():
                        for part in msg.walk():
                            if part.get_content_type() == "text/plain":
                                mail.Body = part.get_payload(decode=True).decode('utf-8', errors='ignore')
                                break
                            elif part.get_content_type() == "text/html":
                                mail.HTMLBody = part.get_payload(decode=True).decode('utf-8', errors='ignore')
                    else:
                        content = msg.get_payload(decode=True)
                        if content:
                            mail.Body = content.decode('utf-8', errors='ignore')
                        else:
                            mail.Body = str(msg.get_payload())
                    
                    # Set sender
                    mail.SenderName = msg.get('From', '')
                    
                    # Set recipients
                    to_addrs = msg.get('To', '')
                    if to_addrs:
                        mail.To = to_addrs
                    
                    cc_addrs = msg.get('Cc', '')
                    if cc_addrs:
                        mail.CC = cc_addrs
                    
                    # Set date
                    date_str = msg.get('Date', '')
                    if date_str:
                        try:
                            date_obj = parsedate_to_datetime(date_str)
                            mail.SentOn = date_obj
                        except:
                            pass
                    
                    # Save to PST
                    mail.Save()
                    mail.Move(inbox)
                    
                    self.processed += 1
                    
                    if self.processed % 5 == 0:
                        pct = 20 + int((self.processed / self.total) * 75)
                        self.update_ui(f"Converting messages ({self.processed}/{self.total})", pct)
                
                except Exception as e:
                    print(f"Error converting message: {e}")
                    continue
            
            mbox.close()
            
            self.show_success(self.processed, "PST")
            
        except Exception as e:
            self.show_error(str(e))
    
    def count_all_messages(self, folder):
        count = 0
        try:
            items = folder.Items
            for i in range(items.Count):
                try:
                    if items[i + 1].Class == 43:
                        count += 1
                except:
                    pass
            
            for subfolder in folder.Folders:
                count += self.count_all_messages(subfolder)
        except:
            pass
        return count
    
    def process_pst_folders(self, folder, mbox):
        try:
            items = folder.Items
            folder_name = folder.Name
            
            for i in range(items.Count):
                try:
                    item = items[i + 1]
                    
                    if item.Class == 43:
                        msg = EmailMessage()
                        msg['Subject'] = getattr(item, 'Subject', '(No Subject)') or '(No Subject)'
                        
                        # From
                        sender_name = getattr(item, 'SenderName', '') or ''
                        sender_email = getattr(item, 'SenderEmailAddress', '') or ''
                        
                        if sender_email and '@' in sender_email and '/o=' not in sender_email:
                            if sender_name:
                                msg['From'] = f'"{sender_name}" <{sender_email}>'
                            else:
                                msg['From'] = sender_email
                        elif sender_name:
                            msg['From'] = f'"{sender_name}" <{sender_name.replace(" ", ".").lower()}@sender.local>'
                        else:
                            msg['From'] = 'unknown-sender@sender.local'
                        
                        # To
                        to_prop = getattr(item, 'To', '') or ''
                        if to_prop:
                            msg['To'] = to_prop
                        
                        # Date
                        try:
                            sent = getattr(item, 'SentOn', None)
                            msg['Date'] = formatdate(sent.timestamp()) if sent else formatdate()
                        except:
                            msg['Date'] = formatdate()
                        
                        msg['Message-ID'] = make_msgid()
                        
                        # Body
                        try:
                            html_body = getattr(item, 'HTMLBody', '') or ''
                            if html_body:
                                msg.set_content(html_body, subtype='html')
                            else:
                                body = getattr(item, 'Body', '') or ''
                                msg.set_content(body if body else '')
                        except:
                            body = getattr(item, 'Body', '') or ''
                            msg.set_content(body if body else '')
                        
                        mbox.add(msg)
                        self.processed += 1
                        
                        if self.processed % 5 == 0:
                            pct = 25 + int((self.processed / self.total) * 70)
                            self.update_ui(f"Converting: {folder_name} ({self.processed}/{self.total})", pct)
                except:
                    pass
            
            for subfolder in folder.Folders:
                self.process_pst_folders(subfolder, mbox)
        except:
            pass
    
    def update_ui(self, text, percentage):
        self.status_label.config(text=text)
        self.detail_label.config(text=f"{percentage}% complete")
        self.progress_bar['value'] = percentage
        self.root.update()
    
    def show_success(self, count, file_type):
        self.progress_bar['value'] = 100
        self.status_label.config(text="✓ Conversion Complete!")
        self.detail_label.config(text=f"Successfully converted {count} messages to {file_type}")
        self.convert_btn.config(state="normal", text="▶ Start Conversion", bg=self.primary_color)
        
        self.result_frame.pack(pady=10)
        
        for widget in self.result_frame.winfo_children():
            widget.destroy()
        
        tk.Button(
            self.result_frame,
            text="📂 Open Output Folder",
            command=lambda: subprocess.Popen(f'explorer /select,"{self.output_file}"'),
            bg="#28a745",
            fg="white",
            font=("Arial", 11, "bold"),
            padx=20,
            pady=10,
            relief="flat",
            cursor="hand2"
        ).pack(side="left", padx=5)
        
        tk.Button(
            self.result_frame,
            text="📋 Copy Path",
            command=self.copy_path,
            bg="#007bff",
            fg="white",
            font=("Arial", 11, "bold"),
            padx=20,
            pady=10,
            relief="flat",
            cursor="hand2"
        ).pack(side="left", padx=5)
        
        messagebox.showinfo(
            "Success!",
            f"✓ Conversion Complete!\n\n"
            f"Messages converted: {count}\n"
            f"Output: {os.path.basename(self.output_file)}"
        )
    
    def show_error(self, error):
        self.progress_bar['value'] = 0
        self.convert_btn.config(state="normal", text="▶ Start Conversion", bg=self.primary_color)
        messagebox.showerror("Error", f"Conversion failed:\n\n{error}")
        print(f"ERROR: {error}")
    
    def copy_path(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self.output_file)
        messagebox.showinfo("Copied", "File path copied to clipboard!")

def main():
    root = tk.Tk()
    app = EmailConverterGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()