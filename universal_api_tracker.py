import asyncio
import sys
import re
import urllib.parse
from datetime import datetime
import pandas as pd
from playwright.async_api import async_playwright, Request, Response

# ========================================================
# GLOBAL STATE
# ========================================================
captured_apis = []
current_module = ""
current_action = ""
is_recording = False
total_apis_captured = 0

# ========================================================
# FILTERING CONFIGURATION
# ========================================================
# These domains are typical analytics or third-party tracking that clutter the API report
IGNORED_DOMAINS = [
    'google-analytics.com', 'analytics', 'hotjar.com', 'mixpanel.com',
    'segment.com', 'sentry.io', 'datadoghq.com', 'clarity.ms', 'posthog.com',
    'facebook.com/tr', 'google.com/pagead', 'doubleclick.net', 'nr-data.net'
]

# We want to ignore static assets, but NOT document or fetch/xhr.
IGNORED_RESOURCE_TYPES = {
    'stylesheet', 'image', 'font', 'media', 'manifest', 'script'
}

# We also check file extensions just in case they are served with different resource types
IGNORED_EXTENSIONS = (
    '.js', '.css', '.png', '.jpg', '.jpeg', '.gif', '.svg', 
    '.woff', '.woff2', '.ttf', '.eot', '.ico', '.webm', '.mp4'
)

# ========================================================
# HELPERS
# ========================================================
async def get_input(prompt: str) -> str:
    """Non-blocking input extraction for async loops."""
    loop = asyncio.get_event_loop()
    print(prompt, end='', flush=True)
    line = await loop.run_in_executor(None, sys.stdin.readline)
    return line.strip()

def is_ignored_request(request: Request) -> bool:
    """Determine if a Playwright request should be ignored."""
    try:
        # Ignore basically static resources
        if request.resource_type in IGNORED_RESOURCE_TYPES:
            return True
            
        url = request.url.lower()
        base_url = urllib.parse.urlparse(url).path
        
        # Check static file extensions
        if base_url.endswith(IGNORED_EXTENSIONS):
            return True
            
        # Ignore tracking domains
        if any(domain in url for domain in IGNORED_DOMAINS):
            return True
            
        return False
    except Exception:
        # If any parsing error occurs, default to not ignoring to be safe
        return False

def normalize_endpoint(url: str) -> tuple[str, bool]:
    """
    Strips query parameters and replaces dynamic parts (IDs, UUIDs, Tokens)
    with '{dynamic_id}'. Returns (normalized_endpoint, is_dynamic).
    """
    parsed = urllib.parse.urlparse(url)
    path = parsed.path
    if path.endswith('/'):
        path = path[:-1]
        
    segments = path.split('/')
    normalized_segments = []
    is_dynamic = False
    
    # Heuristics for dynamic segments
    uuid_regex = re.compile(r'^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$', re.I)
    numeric_regex = re.compile(r'^\d+$')
    token_regex = re.compile(r'^[A-Za-z0-9_-]{20,}$')
    
    for seg in segments:
        if not seg:
            normalized_segments.append(seg)
            continue
            
        # If segment looks like an ID, UUID or large Token, replace it
        if uuid_regex.match(seg) or numeric_regex.match(seg) or token_regex.match(seg):
            normalized_segments.append('{dynamic_id}')
            is_dynamic = True
        else:
            normalized_segments.append(seg)
            
    normalized_path = '/'.join(normalized_segments)
    if not normalized_path:
        normalized_path = '/'
        
    return normalized_path, is_dynamic

# ========================================================
# PLAYWRIGHT HANDLERS
# ========================================================
async def handle_request(request: Request):
    """Fired automatically when a request is made."""
    global total_apis_captured
    
    if not is_recording:
        return
        
    if is_ignored_request(request):
        return
        
    try:
        method = request.method
        url = request.url
        req_type = request.resource_type
        
        normalized_endpoint, is_dynamic = normalize_endpoint(url)
        
        api_entry = {
            'Timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'Module': current_module,
            'Action': current_action,
            'API_Endpoint': normalized_endpoint,
            'Full_URL': url,
            'Method': method,
            'Resource_Type': req_type,
            'Is_Dynamic_API': 'Yes' if is_dynamic else 'No',
            'Status': '' # Will update down the line if response completes
        }
        
        captured_apis.append(api_entry)
        total_apis_captured += 1
        
        # Real-time Terminal Feedback
        print(f"\n[API DETECTED]")
        print(f"Method: {method}")
        print(f"URL: {url}")
        print(f"Type: {req_type}")
        print(f"Module: {current_module}")
        print(f"Action: {current_action}")
        print(f"Total APIs captured: {total_apis_captured}")
        # Reprint the command line prompt softly if blocked on input
        print("> ", end="", flush=True)
    except Exception as e:
        print(f"\n[ERROR] Failed processing request: {e}")

async def handle_response(response: Response):
    """Secondary listener to capture Status code of tracked APIs"""
    if not is_recording:
        return
    try:
        req = response.request
        # Look for the corresponding request backwards since it's most recent
        for entry in reversed(captured_apis):
            if entry['Full_URL'] == req.url and entry['Method'] == req.method:
                entry['Status'] = response.status
                break
    except Exception:
        pass

# ========================================================
# EXPORT LOGIC
# ========================================================
def export_to_excel():
    """Generates the structured Excel report."""
    if not captured_apis:
        print("\nNo APIs were captured. Skipping export.")
        return
        
    print("\nPreparing export mapping data...")
    df = pd.DataFrame(captured_apis)
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f"API_Report_{timestamp}.xlsx"
    
    try:
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            # 1. RAW_LOGS
            df.to_excel(writer, sheet_name='RAW_LOGS', index=False)
            
            # 2. UNIQUE_APIS
            unique_apis = df.groupby('API_Endpoint').size().reset_index(name='Count')
            unique_apis.to_excel(writer, sheet_name='UNIQUE_APIS', index=False)
            
            # 3. MODULE_WISE_APIS
            module_wise = df.groupby('Module').size().reset_index(name='API_Count')
            module_wise.to_excel(writer, sheet_name='MODULE_WISE_APIS', index=False)
            
            # 4. ACTION_SUMMARY
            action_summary = df.groupby('Action').size().reset_index(name='API_Count')
            action_summary.to_excel(writer, sheet_name='ACTION_SUMMARY', index=False)
            
        print(f"✅ EXPORT SUCCESSFUL! File saved as: {filename}")
        
    except Exception as e:
        print(f"❌ Failed to export Excel: {e}")

# ========================================================
# MAIN LOOP
# ========================================================
async def main():
    global current_module, current_action, is_recording, total_apis_captured
    
    print("========================================")
    print("      UNIVERSAL API TRACKER TOOL        ")
    print("========================================")
    
    url = await get_input("Enter URL: ")
    if not url:
        print("URL cannot be empty. Exiting.")
        return
        
    if not url.startswith('http://') and not url.startswith('https://'):
        url = 'https://' + url
        
    async with async_playwright() as p:
        print("\n[+] Launching browser...")
        # Start non-headless
        browser = await p.chromium.launch(headless=False)
        context = await browser.new_context(viewport={'width': 1280, 'height': 800})
        
        # Attach listeners BEFORE navigation
        context.on("request", handle_request)
        context.on("response", handle_response)
        
        page = await context.new_page()
        print("Browser launched successfully.\n")
        
        print(f"Navigating to {url} ...")
        try:
            await page.goto(url, wait_until='networkidle', timeout=60000)
            print("Page loaded successfully.\n")
        except Exception as e:
            # Not a critical error if it times out but continues
            print(f"Warning during navigation: {e}")
            
        # Interactive CLI Flow
        while True:
            current_module = await get_input("\nEnter MODULE name (or 'exit'): ")
            if current_module.strip().lower() == 'exit':
                break
                
            current_action = await get_input("Enter ACTION name (or 'exit'): ")
            if current_action.strip().lower() == 'exit':
                break
                
            is_recording = True
            print("\n-------------------------------------------")
            print("▶ Recording started...")
            print("Waiting for API calls...")
            print("(Perform actions in browser. Type 'stop' here when done)")
            print("-------------------------------------------\n")
            
            while True:
                cmd = await get_input("> ")
                if cmd.strip().lower() == 'stop':
                    print("\nWaiting 3 seconds to capture trailing APIs...")
                    await asyncio.sleep(3)
                    is_recording = False
                    print(f"Recording stopped. Total APIs captured so far: {total_apis_captured}")
                    break
                elif cmd.strip().lower() == 'exit':
                    is_recording = False
                    break
                    
            if cmd.strip().lower() == 'exit':
                break
                
            cont = await get_input("\nContinue? (yes/no): ")
            if cont.strip().lower() not in ['yes', 'y']:
                break
                
        print("\nClosing browser...")
        await browser.close()
        
    # Proceed to Export once Browser closes
    export_to_excel()

if __name__ == '__main__':
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\nProcess interrupted by user.")
        export_to_excel()
        sys.exit(0)
