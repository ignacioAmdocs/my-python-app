import requests
import time
from datetime import datetime
import re
import json
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

class InstagramScraper:
    def __init__(self):
        self.should_cancel = False
        self.cookies = {
            'fbm_124024574287414': 'base_domain=.instagram.com',
            'ig_did': 'B39E0EE2-E45A-4925-9464-AC904017119A',
            'datr': 'UXNXaJb5ffzU0wsh0iiu8RtE',
            'ps_l': '1',
            'ps_n': '1',
            'mid': 'aG6bzAALAAGb1M60YFQilO7rX42_',
            'csrftoken': '4o1w3rScUUQUke1Jr0b7yF9U6EWLeNcX',
            'sessionid': '70153454238%3A8117joxooCmoo4%3A0%3AAYgw8IU_ePZjrfxCLnkzQ77lEwTRgh3pEKQOV26A6w',
            'ds_user_id': '70153454238',
            'rur': '"NCG\\05470153454238\\0541793466199:01fe668b8ca64a7d2ad28923993dac4d7fc960e2476e1bb887d9a2edbf599179acf6f459"',
            'wd': '955x962',
        }

    def extract_json_key(self, text, key_name="xdt_api__v1__media__media_id__comments__connection"):
        """Extract a JSON key and its value from text."""
        pattern = rf'"{re.escape(key_name)}"\s*:\s*'
        match = re.search(pattern, text)
        
        if not match:
            return None
        
        start = match.end()
        braces = 0
        
        for i, char in enumerate(text[start:], start):
            if char == '{':
                braces += 1
            elif char == '}':
                braces -= 1
                if braces == 0:
                    return json.loads(text[start:i+1])
        
        return None

    def scrape_post(self, link, progress_callback):
        """Scrape comments from a single Instagram post."""
        if self.should_cancel:
            return None
            
        comments_set = set()
        comment_data = {}
        
        progress_callback(f"Fetching post: {link}", 0)
        
        headers = {
            'accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7',
            'accept-language': 'en-US,en;q=0.9,es;q=0.8,pt;q=0.7,pl;q=0.6,es-AR;q=0.5',
            'dpr': '1',
            'priority': 'u=0, i',
            'sec-ch-prefers-color-scheme': 'light',
            'sec-ch-ua': '"Microsoft Edge";v="141", "Not?A_Brand";v="8", "Chromium";v="141"',
            'sec-ch-ua-full-version-list': '"Microsoft Edge";v="141.0.3537.85", "Not?A_Brand";v="8.0.0.0", "Chromium";v="141.0.7390.108"',
            'sec-ch-ua-mobile': '?0',
            'sec-ch-ua-model': '""',
            'sec-ch-ua-platform': '"Windows"',
            'sec-ch-ua-platform-version': '"10.0.0"',
            'sec-fetch-dest': 'document',
            'sec-fetch-mode': 'navigate',
            'sec-fetch-site': 'none',
            'sec-fetch-user': '?1',
            'upgrade-insecure-requests': '1',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36 Edg/141.0.0.0',
            'viewport-width': '955',
        }
        
        try:
            response_post = requests.get(link, cookies=self.cookies, headers=headers).text
        except Exception as e:
            raise Exception(f"Failed to fetch post: {str(e)}")
        
        pattern = r'instagram://media\?id=(\d+)'
        match = re.search(pattern, response_post)
        
        if not match:
            raise Exception("Could not extract media ID from post")
        
        media_id = match.group(1)
        progress_callback(f"Found media ID: {media_id}", 5)
        
        result = self.extract_json_key(response_post)
        if not result:
            raise Exception("Could not extract initial comments data")
        
        # Extract initial comments
        for i in result.get('edges', []):
            if self.should_cancel:
                return None
            self._extract_comment(i['node'], comment_data, comments_set)
        
        progress_callback(f"Initial comments loaded: {len(comments_set)}", 10)
        
        # Paginate through remaining comments
        next_comment = result.get('page_info', {}).get('has_next_page')
        cursor = result.get('page_info', {}).get('end_cursor')
        
        headers_api = {
            'accept': '*/*',
            'accept-language': 'en-US,en;q=0.9,es;q=0.8,pt;q=0.7,pl;q=0.6,es-AR;q=0.5',
            'content-type': 'application/x-www-form-urlencoded',
            'x-csrftoken': '4o1w3rScUUQUke1Jr0b7yF9U6EWLeNcX',
            'x-ig-app-id': '936619743392459',
            'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36 Edg/141.0.0.0',
        }
        
        params = {
            'can_support_threading': 'true',
            'sort_order': 'recent',
        }
        
        iteration = 0
        max_iterations = 100
        
        try:
            while next_comment and iteration < max_iterations:
                if self.should_cancel:
                    return None
                    
                iteration += 1
                progress_val = min(10 + (iteration * 40 / max_iterations), 50)
                progress_callback(f"Loading page {iteration}... ({len(comments_set)} comments)", progress_val)
                
                time.sleep(5)
                params['min_id'] = cursor
                
                response = requests.get(
                    f'https://www.instagram.com/api/v1/media/{media_id}/comments/',
                    params=params,
                    cookies=self.cookies,
                    headers=headers_api,
                ).json()
                
                for comment in response.get('comments', []):
                    if self.should_cancel:
                        return None
                    self._extract_comment(comment, comment_data, comments_set, is_api=True)
                
                if response.get('has_more_headload_comments'):
                    cursor = response.get('next_min_id')
                    next_comment = True
                else:
                    next_comment = False
                    
        except Exception as e:
            progress_callback(f"Pagination ended: {str(e)}", 50)
        
        # Fetch child comments
        progress_callback(f"Fetching replies... ({len(comments_set)} comments)", 55)
        comments_set_copy = comments_set.copy()
        
        headers_child = headers_api.copy()
        headers_child['x-fb-friendly-name'] = 'PolarisPostChildCommentsQuery'
        headers_child['x-root-field-name'] = 'xdt_api__v1__media__media_id__comments__parent_comment_id__child_comments__connection'
        
        total_parents = sum(1 for cid in comments_set_copy if comment_data[cid]['Child_Comment_Count'] != 0)
        current_parent = 0
        
        for parent_id in comments_set_copy:
            if self.should_cancel:
                return None
                
            try:
                if comment_data[parent_id]['Child_Comment_Count'] != 0:
                    current_parent += 1
                    progress_val = 55 + (current_parent * 35 / max(total_parents, 1))
                    progress_callback(f"Fetching replies {current_parent}/{total_parents}... ({len(comments_set)} comments)", progress_val)
                    
                    time.sleep(10)
                    response = requests.get(
                        f'https://www.instagram.com/api/v1/media/{media_id}/comments/{parent_id}/child_comments/',
                        params={'min_id': ''},
                        cookies=self.cookies,
                        headers=headers_child,
                    ).json()
                    
                    for child in response.get('child_comments', []):
                        if self.should_cancel:
                            return None
                        self._extract_comment(child, comment_data, comments_set, is_api=True, is_child=True)
                        
            except Exception as e:
                progress_callback(f"Error fetching replies for {parent_id}: {str(e)}", progress_val)
        
        progress_callback(f"Scraping complete! Total comments: {len(comments_set)}", 90)
        
        return {
            'media_id': media_id,
            'comments': comment_data,
            'comments_set': comments_set
        }

    def _extract_comment(self, node, comment_data, comments_set, is_api=False, is_child=False):
        """Extract comment data from node."""
        try:
            comment_id = node.get('pk') if is_api else node.get('pk')
            user_id = node['user']['pk']
            is_verified = node['user']['is_verified']
            profile_pic_url = node['user']['profile_pic_url']
            username = node['user'].get('username', '').replace(',', ';').strip().replace('\n', '')
            text = node.get('text', '').replace(',', ';').strip().replace('\n', ' ')
            created_at = node.get('created_at')
            
            created_date = None
            created_time = None
            if created_at:
                dt = datetime.fromtimestamp(created_at)
                created_date = dt.strftime('%Y/%m/%d')
                created_time = dt.strftime('%H:%M')
            
            comment_like_count = node.get('comment_like_count', 0)
            child_comment_count = node.get('child_comment_count', 0)
            replied_to_comment_id = node.get('replied_to_comment_id') if is_child else None
            
            comments_set.add(comment_id)
            comment_data[comment_id] = {
                'Comment_Id': comment_id,
                'User_Id': user_id,
                'Fecha': created_date,
                'Horario': created_time,
                'Child_Comment_Count': child_comment_count,
                'User_Username': username,
                'User_Verified': is_verified,
                'User_Profile_Pic': profile_pic_url,
                'Likes': comment_like_count,
                'replied_to_comment_id': replied_to_comment_id,
                'Comment': text
            }
        except Exception as e:
            print(f"Error extracting comment: {str(e)}")

    def save_to_excel(self, data, output_path, progress_callback):
        """Save comments to Excel file."""
        progress_callback("Creating Excel file...", 95)
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Comments"
        
        # Headers
        headers = ['Comment_Id', 'User_Id', 'Fecha', 'Horario', 'Child_Comment_Count', 
                   'User_Username', 'User_Verified', 'User_Profile_Pic', 'Likes', 
                   'replied_to_comment_id', 'Comment']
        
        # Style headers
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Write data
        for row, comment_id in enumerate(data['comments_set'], 2):
            comment = data['comments'][comment_id]
            ws.cell(row=row, column=1, value=comment['Comment_Id'])
            ws.cell(row=row, column=2, value=comment['User_Id'])
            ws.cell(row=row, column=3, value=comment['Fecha'])
            ws.cell(row=row, column=4, value=comment['Horario'])
            ws.cell(row=row, column=5, value=comment['Child_Comment_Count'])
            ws.cell(row=row, column=6, value=comment['User_Username'])
            ws.cell(row=row, column=7, value=comment['User_Verified'])
            ws.cell(row=row, column=8, value=comment['User_Profile_Pic'])
            ws.cell(row=row, column=9, value=comment['Likes'])
            ws.cell(row=row, column=10, value=comment['replied_to_comment_id'])
            ws.cell(row=row, column=11, value=comment['Comment'])
        
        # Adjust column widths
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column].width = adjusted_width
        
        wb.save(output_path)
        progress_callback("Excel file saved!", 100)


class ScraperGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Instagram Comments Scraper")
        self.root.geometry("700x500")
        self.root.resizable(False, False)
        
        self.scraper = InstagramScraper()
        self.urls = []
        self.current_url_index = 0
        self.is_running = False
        self.start_time = None
        
        self.setup_ui()
        
    def setup_ui(self):
        # Main frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Title
        title = ttk.Label(main_frame, text="Instagram Comments Scraper", 
                         font=("Arial", 16, "bold"))
        title.grid(row=0, column=0, columnspan=2, pady=(0, 20))
        
        # File selection
        ttk.Label(main_frame, text="Select file with Instagram URLs:").grid(row=1, column=0, sticky=tk.W, pady=5)
        
        file_frame = ttk.Frame(main_frame)
        file_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 20))
        
        self.file_label = ttk.Label(file_frame, text="No file selected", foreground="gray")
        self.file_label.grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        
        select_btn = ttk.Button(file_frame, text="Browse...", command=self.select_file)
        select_btn.grid(row=0, column=1)
        
        # Progress section
        progress_frame = ttk.LabelFrame(main_frame, text="Progress", padding="10")
        progress_frame.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 20))
        
        self.status_label = ttk.Label(progress_frame, text="Ready to start", foreground="green")
        self.status_label.grid(row=0, column=0, sticky=tk.W, pady=(0, 10))
        
        self.progress_bar = ttk.Progressbar(progress_frame, length=600, mode='determinate')
        self.progress_bar.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        info_frame = ttk.Frame(progress_frame)
        info_frame.grid(row=2, column=0, sticky=(tk.W, tk.E))
        
        self.url_counter_label = ttk.Label(info_frame, text="URLs: 0/0")
        self.url_counter_label.grid(row=0, column=0, sticky=tk.W)
        
        self.time_label = ttk.Label(info_frame, text="Estimated time: --:--")
        self.time_label.grid(row=0, column=1, sticky=tk.E, padx=(20, 0))
        
        info_frame.columnconfigure(1, weight=1)
        
        # Buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=4, column=0, columnspan=2, pady=(0, 10))
        
        self.start_btn = ttk.Button(button_frame, text="Start Scraping", 
                                    command=self.start_scraping, state=tk.DISABLED)
        self.start_btn.grid(row=0, column=0, padx=5)
        
        self.skip_btn = ttk.Button(button_frame, text="Skip Current URL", 
                                   command=self.skip_current, state=tk.DISABLED)
        self.skip_btn.grid(row=0, column=1, padx=5)
        
        self.cancel_btn = ttk.Button(button_frame, text="Cancel All", 
                                     command=self.cancel_all, state=tk.DISABLED)
        self.cancel_btn.grid(row=0, column=2, padx=5)
        
        # Output log
        log_frame = ttk.LabelFrame(main_frame, text="Log", padding="10")
        log_frame.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        self.log_text = tk.Text(log_frame, height=10, width=80, state=tk.DISABLED)
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.log_text['yscrollcommand'] = scrollbar.set
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(5, weight=1)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        
    def log_message(self, message):
        """Add message to log."""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"{datetime.now().strftime('%H:%M:%S')} - {message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        
    def select_file(self):
        """Open file dialog to select URLs file."""
        filename = filedialog.askopenfilename(
            title="Select URLs file",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )
        
        if filename:
            try:
                with open(filename, 'r', encoding='utf-8') as f:
                    self.urls = [line.strip() for line in f if line.strip()]
                
                if not self.urls:
                    messagebox.showwarning("Warning", "The file is empty or contains no valid URLs")
                    return
                
                self.file_label.config(text=f"{len(self.urls)} URLs loaded from {os.path.basename(filename)}")
                self.start_btn.config(state=tk.NORMAL)
                self.url_counter_label.config(text=f"URLs: 0/{len(self.urls)}")
                self.log_message(f"Loaded {len(self.urls)} URLs from file")
                
            except Exception as e:
                messagebox.showerror("Error", f"Failed to read file: {str(e)}")
                
    def start_scraping(self):
        """Start the scraping process."""
        if not self.urls:
            messagebox.showwarning("Warning", "Please select a file with URLs first")
            return
        
        self.is_running = True
        self.current_url_index = 0
        self.start_time = time.time()
        
        self.start_btn.config(state=tk.DISABLED)
        self.skip_btn.config(state=tk.NORMAL)
        self.cancel_btn.config(state=tk.NORMAL)
        
        self.log_message("Starting scraping process...")
        
        # Start scraping in separate thread
        thread = threading.Thread(target=self.scraping_worker, daemon=True)
        thread.start()
        
    def scraping_worker(self):
        """Worker thread for scraping."""
        for i, url in enumerate(self.urls):
            if not self.is_running:
                self.root.after(0, self.log_message, "Scraping cancelled by user")
                break
            
            self.current_url_index = i
            self.scraper.should_cancel = False
            
            self.root.after(0, self.url_counter_label.config, 
                          {"text": f"URLs: {i+1}/{len(self.urls)}"})
            self.root.after(0, self.log_message, f"Processing URL {i+1}/{len(self.urls)}: {url}")
            
            try:
                result = self.scraper.scrape_post(url, self.update_progress)
                
                if result and not self.scraper.should_cancel:
                    # Get executable directory
                    if getattr(sys, 'frozen', False):
                        output_dir = os.path.dirname(sys.executable)
                    else:
                        output_dir = os.path.dirname(os.path.abspath(__file__))
                    
                    output_file = os.path.join(output_dir, f"Instagram_Comments_{result['media_id']}.xlsx")
                    
                    self.scraper.save_to_excel(result, output_file, self.update_progress)
                    self.root.after(0, self.log_message, f"✓ Saved: {os.path.basename(output_file)}")
                    
                elif self.scraper.should_cancel:
                    self.root.after(0, self.log_message, f"⊗ Skipped: {url}")
                    
            except Exception as e:
                self.root.after(0, self.log_message, f"✗ Error processing {url}: {str(e)}")
            
            self.root.after(0, self.progress_bar.config, {"value": 0})
            
        self.root.after(0, self.scraping_complete)
        
    def update_progress(self, message, value):
        """Update progress bar and status."""
        self.root.after(0, self.progress_bar.config, {"value": value})
        self.root.after(0, self.status_label.config, {"text": message})
        
        # Calculate estimated time
        if self.start_time and self.current_url_index > 0:
            elapsed = time.time() - self.start_time
            avg_time = elapsed / (self.current_url_index + 1)
            remaining = (len(self.urls) - self.current_url_index - 1) * avg_time
            
            mins = int(remaining // 60)
            secs = int(remaining % 60)
            self.root.after(0, self.time_label.config, 
                          {"text": f"Estimated time: {mins:02d}:{secs:02d}"})
        
    def skip_current(self):
        """Skip the current URL being scraped."""
        self.scraper.should_cancel = True
        self.log_message(f"Skipping current URL...")
        
    def cancel_all(self):
        """Cancel all scraping."""
        if messagebox.askyesno("Confirm", "Are you sure you want to cancel all scraping?"):
            self.is_running = False
            self.scraper.should_cancel = True
            self.log_message("Cancelling all operations...")
            
    def scraping_complete(self):
        """Handle scraping completion."""
        self.is_running = False
        self.start_btn.config(state=tk.NORMAL)
        self.skip_btn.config(state=tk.DISABLED)
        self.cancel_btn.config(state=tk.DISABLED)
        self.status_label.config(text="All scraping complete!")
        self.progress_bar.config(value=100)
        self.log_message("=== Scraping process finished ===")
        
        messagebox.showinfo("Complete", f"Scraping completed!\nProcessed {len(self.urls)} URLs")


def main():
    root = tk.Tk()
    app = ScraperGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()