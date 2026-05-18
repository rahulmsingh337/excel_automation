import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import json
import urllib.request
import urllib.error
import base64
import shutil
from datetime import datetime

API_URL = "https://api.anthropic.com/v1/messages"
MODEL = "claude-sonnet-4-20250514"

SYSTEM_PROMPT = """You are an expert Excel analyst and data manipulation specialist.
The user wants to perform operations on an Excel or CSV file.

When the user describes a task:
1. Write precise, working Python code using pandas and openpyxl
2. Return ONLY valid JSON, no markdown, no extra text

JSON format:
{
  "explanation": "What the code does in plain English",
  "python_code": "complete executable Python code",
  "summary": "One-line summary of operation performed"
}

Rules for the Python code:
- Always read from: input_path (variable already set)
- Always write to: output_path (variable already set)
- Use pandas for data operations, openpyxl for formatting
- Use Excel formulas (=SUM(...)) not hardcoded values where possible
- Handle errors gracefully
- The code must be complete and runnable as-is
- Import all needed libraries inside the code

Example code structure:
import pandas as pd
from openpyxl import load_workbook
...
df = pd.read_excel(input_path)
# do operations
df.to_excel(output_path, index=False)
"""

class ExcelAgentApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Agent — AI Analyst")
        self.root.geometry("900x680")
        self.root.minsize(800, 580)
        self.root.configure(bg="#f5f5f3")

        self.api_key = tk.StringVar()
        self.current_file = tk.StringVar()
        self.history = []
        self.last_output = None

        self._build_ui()
        self._load_api_key()

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self.root, bg="#1D6F42", height=52)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="⬛ Excel Agent", bg="#1D6F42", fg="white",
                 font=("Segoe UI", 15, "bold")).pack(side="left", padx=18, pady=12)
        tk.Label(hdr, text="AI-powered Excel analyst for Windows",
                 bg="#1D6F42", fg="#a8d5b5", font=("Segoe UI", 10)).pack(side="left")

        # API Key bar
        api_bar = tk.Frame(self.root, bg="#fffbe6", pady=6)
        api_bar.pack(fill="x")
        tk.Label(api_bar, text="Anthropic API Key:", bg="#fffbe6",
                 font=("Segoe UI", 9), fg="#555").pack(side="left", padx=(14, 4))
        self.key_entry = tk.Entry(api_bar, textvariable=self.api_key,
                                  show="*", width=48, font=("Segoe UI", 9),
                                  relief="solid", bd=1)
        self.key_entry.pack(side="left", padx=4)
        tk.Button(api_bar, text="Save Key", command=self._save_api_key,
                  bg="#1D6F42", fg="white", font=("Segoe UI", 9),
                  relief="flat", padx=8, cursor="hand2").pack(side="left", padx=4)
        self.key_status = tk.Label(api_bar, text="", bg="#fffbe6",
                                    font=("Segoe UI", 9), fg="#1D6F42")
        self.key_status.pack(side="left", padx=4)

        # Main area
        main = tk.Frame(self.root, bg="#f5f5f3")
        main.pack(fill="both", expand=True, padx=12, pady=10)

        # Left sidebar
        sidebar = tk.Frame(main, bg="#ffffff", width=220,
                           relief="solid", bd=1)
        sidebar.pack(side="left", fill="y", padx=(0, 10))
        sidebar.pack_propagate(False)

        tk.Label(sidebar, text="FILE", bg="#ffffff", fg="#888",
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(14, 4))

        self.upload_btn = tk.Button(sidebar, text="📂  Upload Excel / CSV",
                                    command=self._upload_file,
                                    bg="#1D6F42", fg="white",
                                    font=("Segoe UI", 10), relief="flat",
                                    padx=10, pady=8, cursor="hand2",
                                    activebackground="#155233",
                                    activeforeground="white")
        self.upload_btn.pack(fill="x", padx=12, pady=(0, 6))

        self.file_label = tk.Label(sidebar, text="No file loaded",
                                   bg="#f0f0ee", fg="#666",
                                   font=("Segoe UI", 9), wraplength=190,
                                   justify="left", padx=8, pady=6, relief="flat")
        self.file_label.pack(fill="x", padx=12)

        self.download_btn = tk.Button(sidebar, text="💾  Download Result",
                                      command=self._download_result,
                                      bg="#0c447c", fg="white",
                                      font=("Segoe UI", 10), relief="flat",
                                      padx=10, pady=8, cursor="hand2",
                                      state="disabled",
                                      activebackground="#083260",
                                      activeforeground="white")
        self.download_btn.pack(fill="x", padx=12, pady=8)

        ttk.Separator(sidebar, orient="horizontal").pack(fill="x", padx=12, pady=4)

        tk.Label(sidebar, text="QUICK TASKS", bg="#ffffff", fg="#888",
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=14, pady=(4, 4))

        quick_tasks = [
            ("➕ Add totals row", "Add a SUM total row at the bottom for all numeric columns"),
            ("🔁 Remove duplicates", "Remove all duplicate rows"),
            ("📊 Add % change col", "Add a column showing % change between the last two numeric columns"),
            ("✨ Clean data", "Trim whitespace, fix capitalization, remove blank rows"),
            ("🔽 Sort descending", "Sort by the first numeric column, descending"),
            ("🔍 Summary stats", "Add a new Summary sheet with count, sum, average, min, max for each numeric column"),
            ("🎨 Highlight top 10%", "Highlight cells in the top 10% of values in each numeric column in green"),
            ("💱 Format as currency", "Format all numeric columns as currency with 2 decimal places"),
        ]

        for label, prompt in quick_tasks:
            btn = tk.Button(sidebar, text=label,
                            command=lambda p=prompt: self._quick_task(p),
                            bg="#ffffff", fg="#333", font=("Segoe UI", 9),
                            relief="flat", anchor="w", padx=10, pady=5,
                            cursor="hand2", activebackground="#f0f0ee")
            btn.pack(fill="x", padx=8, pady=1)

        # Chat area
        chat_frame = tk.Frame(main, bg="#f5f5f3")
        chat_frame.pack(side="left", fill="both", expand=True)

        # Output log
        tk.Label(chat_frame, text="Chat & Output", bg="#f5f5f3",
                 font=("Segoe UI", 10, "bold"), fg="#333").pack(anchor="w", pady=(0, 4))

        self.log = scrolledtext.ScrolledText(chat_frame, font=("Segoe UI", 10),
                                              bg="#ffffff", fg="#222",
                                              relief="solid", bd=1,
                                              wrap="word", state="disabled",
                                              padx=10, pady=10)
        self.log.pack(fill="both", expand=True)
        self.log.tag_config("agent", foreground="#1D6F42", font=("Segoe UI", 10, "bold"))
        self.log.tag_config("user", foreground="#0c447c", font=("Segoe UI", 10, "bold"))
        self.log.tag_config("error", foreground="#cc0000", font=("Segoe UI", 10, "bold"))
        self.log.tag_config("code", foreground="#555", font=("Courier New", 9),
                             background="#f5f5f3")
        self.log.tag_config("success", foreground="#1D6F42")

        # Input row
        inp_frame = tk.Frame(chat_frame, bg="#f5f5f3", pady=6)
        inp_frame.pack(fill="x")

        self.input_box = tk.Text(inp_frame, height=3, font=("Segoe UI", 10),
                                  relief="solid", bd=1, padx=8, pady=6,
                                  wrap="word")
        self.input_box.pack(side="left", fill="both", expand=True, padx=(0, 8))
        self.input_box.bind("<Return>", self._on_enter)
        self.input_box.bind("<Shift-Return>", lambda e: None)

        right_btns = tk.Frame(inp_frame, bg="#f5f5f3")
        right_btns.pack(side="left")

        self.send_btn = tk.Button(right_btns, text="Send ▶",
                                   command=self._send,
                                   bg="#1D6F42", fg="white",
                                   font=("Segoe UI", 10, "bold"),
                                   relief="flat", padx=14, pady=8,
                                   cursor="hand2",
                                   activebackground="#155233",
                                   activeforeground="white")
        self.send_btn.pack(fill="x", pady=(0, 4))

        tk.Button(right_btns, text="Clear Chat",
                  command=self._clear_chat,
                  bg="#eee", fg="#555", font=("Segoe UI", 9),
                  relief="flat", padx=10, pady=5,
                  cursor="hand2").pack(fill="x")

        tk.Label(chat_frame, text="Press Enter to send  •  Shift+Enter for new line",
                 bg="#f5f5f3", fg="#aaa", font=("Segoe UI", 8)).pack(anchor="w")

        self._log("Agent", "Hello! Upload an Excel or CSV file, then tell me what to do with it.\n\nExample tasks:\n• Add a column multiplying col B by col C\n• Remove rows where Revenue is 0\n• Add running total column\n• Create summary sheet with totals by category\n• Highlight duplicates in red\n\nI'll process your file and let you download the result.")

    def _log(self, who, msg, tag=None):
        self.log.config(state="normal")
        if who == "Agent":
            self.log.insert("end", "Agent: ", "agent")
        elif who == "You":
            self.log.insert("end", "You: ", "user")
        elif who == "Error":
            self.log.insert("end", "Error: ", "error")
        elif who == "Code":
            self.log.insert("end", "\n─── Python Code ───\n", "agent")
            self.log.insert("end", msg + "\n───────────────────\n\n", "code")
            self.log.config(state="disabled")
            self.log.see("end")
            return
        self.log.insert("end", msg + "\n\n", tag)
        self.log.config(state="disabled")
        self.log.see("end")

    def _upload_file(self):
        path = filedialog.askopenfilename(
            title="Select Excel or CSV file",
            filetypes=[("Excel/CSV files", "*.xlsx *.xls *.csv"), ("All files", "*.*")]
        )
        if not path:
            return
        self.current_file.set(path)
        fname = os.path.basename(path)
        size = os.path.getsize(path) / 1024
        self.file_label.config(text=f"✅ {fname}\n{size:.1f} KB", fg="#1D6F42")
        self.history = []
        self._log("Agent", f"File loaded: {fname}\nWhat would you like to do with it?")

    def _quick_task(self, prompt):
        self.input_box.delete("1.0", "end")
        self.input_box.insert("1.0", prompt)
        self._send()

    def _on_enter(self, event):
        if not event.state & 0x1:
            self._send()
            return "break"

    def _send(self):
        text = self.input_box.get("1.0", "end").strip()
        if not text:
            return
        if not self.api_key.get().strip():
            messagebox.showwarning("API Key Missing", "Please enter your Anthropic API key at the top.")
            return
        if not self.current_file.get():
            messagebox.showwarning("No File", "Please upload an Excel or CSV file first.")
            return

        self.input_box.delete("1.0", "end")
        self._log("You", text)
        self.send_btn.config(state="disabled", text="Working...")
        self.history.append({"role": "user", "content": text})
        threading.Thread(target=self._call_api, args=(text,), daemon=True).start()

    def _call_api(self, user_text):
        key = self.api_key.get().strip()
        input_path = self.current_file.get()
        fname = os.path.basename(input_path)
        base, ext = os.path.splitext(fname)
        out_fname = f"{base}_modified{ext if ext else '.xlsx'}"
        out_path = os.path.join(os.path.dirname(input_path), out_fname)

        context = f"File: {fname}\nTask: {user_text}\n\nInput path variable: input_path = r'{input_path}'\nOutput path variable: output_path = r'{out_path}'"

        messages = self.history[:-1] + [{"role": "user", "content": context}]

        payload = json.dumps({
            "model": MODEL,
            "max_tokens": 1000,
            "system": SYSTEM_PROMPT,
            "messages": messages
        }).encode("utf-8")

        req = urllib.request.Request(API_URL, data=payload, method="POST")
        req.add_header("Content-Type", "application/json")
        req.add_header("x-api-key", key)
        req.add_header("anthropic-version", "2023-06-01")

        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = json.loads(resp.read().decode())
            reply = "".join(b.get("text", "") for b in data.get("content", []))
            self.history.append({"role": "assistant", "content": reply})
            self._process_reply(reply, input_path, out_path, out_fname)
        except urllib.error.HTTPError as e:
            body = e.read().decode()
            self.root.after(0, lambda: self._log("Error", f"API error {e.code}: {body}"))
            self.root.after(0, lambda: self.send_btn.config(state="normal", text="Send ▶"))
        except Exception as e:
            self.root.after(0, lambda: self._log("Error", str(e)))
            self.root.after(0, lambda: self.send_btn.config(state="normal", text="Send ▶"))

    def _process_reply(self, reply, input_path, out_path, out_fname):
        try:
            clean = reply.strip()
            if clean.startswith("```"):
                clean = "\n".join(clean.split("\n")[1:])
            if clean.endswith("```"):
                clean = "\n".join(clean.split("\n")[:-1])
            parsed = json.loads(clean)
        except Exception:
            self.root.after(0, lambda: self._log("Agent", reply))
            self.root.after(0, lambda: self.send_btn.config(state="normal", text="Send ▶"))
            return

        explanation = parsed.get("explanation", "")
        code = parsed.get("python_code", "")

        self.root.after(0, lambda: self._log("Agent", explanation))
        if code:
            self.root.after(0, lambda: self._log("Code", code))
            self.root.after(0, lambda: self._execute_code(code, input_path, out_path, out_fname))
        else:
            self.root.after(0, lambda: self.send_btn.config(state="normal", text="Send ▶"))

    def _execute_code(self, code, input_path, out_path, out_fname):
        try:
            namespace = {"input_path": input_path, "output_path": out_path}
            exec(compile(code, "<excel_agent>", "exec"), namespace)
            self.last_output = out_path
            self.download_btn.config(state="normal")
            self._log("Agent", f"✅ Done! File saved as: {out_fname}\nClick 'Download Result' to save it where you want.", "success")
        except Exception as e:
            self._log("Error", f"Code execution failed: {e}\n\nYou can copy the code above and run it manually in Python.")
        finally:
            self.send_btn.config(state="normal", text="Send ▶")

    def _download_result(self):
        if not self.last_output or not os.path.exists(self.last_output):
            messagebox.showerror("No Result", "No processed file available yet.")
            return
        fname = os.path.basename(self.last_output)
        dest = filedialog.asksaveasfilename(
            title="Save modified file",
            initialfile=fname,
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if dest:
            shutil.copy2(self.last_output, dest)
            messagebox.showinfo("Saved!", f"File saved to:\n{dest}")

    def _clear_chat(self):
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")
        self.history = []
        self.last_output = None
        self.download_btn.config(state="disabled")
        self._log("Agent", "Chat cleared. Upload a file and start fresh.")

    def _save_api_key(self):
        key = self.api_key.get().strip()
        if not key:
            messagebox.showwarning("Empty", "Please enter an API key first.")
            return
        config_path = os.path.join(os.path.expanduser("~"), ".excel_agent_config.json")
        with open(config_path, "w") as f:
            json.dump({"api_key": key}, f)
        self.key_status.config(text="✓ Saved")
        self.root.after(2000, lambda: self.key_status.config(text=""))

    def _load_api_key(self):
        config_path = os.path.join(os.path.expanduser("~"), ".excel_agent_config.json")
        if os.path.exists(config_path):
            try:
                with open(config_path) as f:
                    data = json.load(f)
                self.api_key.set(data.get("api_key", ""))
                self.key_status.config(text="✓ Loaded")
                self.root.after(2000, lambda: self.key_status.config(text=""))
            except Exception:
                pass


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelAgentApp(root)
    root.mainloop()
