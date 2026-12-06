import os
import sys

# UPDATE THIS PATH
BASE_DIR = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\NL_Disclosure_AI_Agent\NL_Disclosure_AI_Agent\extractors"

# All emoji replacements
REPLACEMENTS = {
    # Common emojis in your files
    '🔍': '[SEARCH]',
    '✅': '[OK]',
    '❌': '[ERROR]',
    '⚠️': '[WARN]',
    '⚠': '[WARN]',
    '📄': '[FILE]',
    '📁': '[FOLDER]',
    '📊': '[STATS]',
    '🌐': '[WEB]',
    '🤖': '[BOT]',
    '📡': '[NET]',
    '⬇️': '[DOWN]',
    '⬇': '[DOWN]',
    '💾': '[SAVE]',
    '🎉': '[YAY]',
    '📥': '[IN]',
    '🔥': '[HOT]',
    '💡': '[TIP]',
    '🛑': '[STOP]',
    '🚀': '[GO]',
    '⏳': '[WAIT]',
    '🔧': '[TOOL]',
    '📦': '[PKG]',
    '⏸️': '[PAUSE]',
    '⏸': '[PAUSE]',
    '▶️': '[PLAY]',
    '▶': '[PLAY]',
    '👋': '[HI]',
    'ℹ️': '[INFO]',
    'ℹ': '[INFO]',
    '⭕': '[SKIP]',
    '🎯': '[TARGET]',
    '📋': '[LIST]',
    '🔑': '[KEY]',
    '⚡': '[FAST]',
    '🌟': '[STAR]',
    '💻': '[PC]',
    '📱': '[PHONE]',
    '🖥️': '[SCREEN]',
    '🖥': '[SCREEN]',
    '⌨️': '[KEYBOARD]',
    '⌨': '[KEYBOARD]',
    '🖱️': '[MOUSE]',
    '🖱': '[MOUSE]',
    '📈': '[UP]',
    '📉': '[DOWN]',
    '🔔': '[BELL]',
    '🔕': '[MUTE]',
    '🔒': '[LOCK]',
    '🔓': '[UNLOCK]',
    '🏁': '[FLAG]',
    '🎊': '[PARTY]',
    '🎈': '[BALLOON]',
}

EXTRACTOR_FILES = [
    "acko_extractor.py",
    "bajaj_extractor.py",
    "chola_extractor.py",
    "gci_extractor.py",
    "godigit_extractor.py",
    "icici_lombard_extractor.py",
    "iffcotokio_extractor.py",
    "indusind_reliance_extractor.py",
    "kshema_extractor.py",
    "liberty_extractor.py",
    "magma_extractor.py",
    "manipal_extractor.py",
    "newindia_extractor.py",
    "nic_extractor.py",
    "nivabupna_extractor.py",
    "raheja_extractor.py",
    "tataaig_extractor.py",
    "universal_sompo_extractor.py",
]

def remove_all_unicode(text):
    """Remove ALL Unicode characters above ASCII range"""
    # First do specific replacements
    for emoji, replacement in REPLACEMENTS.items():
        text = text.replace(emoji, replacement)
    
    # Then remove any remaining non-ASCII characters
    result = []
    for char in text:
        if ord(char) < 128:  # ASCII only
            result.append(char)
        elif char in ['\n', '\r', '\t']:  # Keep whitespace
            result.append(char)
        else:
            result.append('[?]')  # Replace unknown Unicode
    
    return ''.join(result)

def fix_file(filepath):
    """Fix a single Python file"""
    try:
        # Read with UTF-8
        with open(filepath, 'r', encoding='utf-8') as f:
            original = f.read()
        
        # Remove Unicode
        fixed = remove_all_unicode(original)
        
        # Check if changes were made
        if fixed != original:
            # Create backup
            backup = filepath + '.original'
            with open(backup, 'w', encoding='utf-8') as f:
                f.write(original)
            
            # Write fixed version
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write(fixed)
            
            return True, "FIXED"
        else:
            return False, "No changes needed"
    
    except Exception as e:
        return False, f"ERROR: {e}"

def main():
    print("="*80)
    print("UNICODE EMOJI REMOVER - COMPREHENSIVE VERSION")
    print("="*80)
    
    if not os.path.exists(BASE_DIR):
        print(f"\nERROR: Directory not found!")
        print(f"Path: {BASE_DIR}")
        print(f"\nPlease update BASE_DIR in this script (line 6)")
        input("\nPress ENTER to exit...")
        return
    
    print(f"\nDirectory: {BASE_DIR}")
    print(f"Processing {len(EXTRACTOR_FILES)} files...\n")
    
    fixed_count = 0
    error_count = 0
    
    for filename in EXTRACTOR_FILES:
        filepath = os.path.join(BASE_DIR, filename)
        
        if not os.path.exists(filepath):
            print(f"[SKIP] {filename:<35} - Not found")
            continue
        
        changed, status = fix_file(filepath)
        
        if changed:
            print(f"[OK] {filename:<35} - {status}")
            fixed_count += 1
        elif "ERROR" in status:
            print(f"[ERR] {filename:<35} - {status}")
            error_count += 1
        else:
            print(f"[OK] {filename:<35} - {status}")
    
    print("\n" + "="*80)
    print("SUMMARY")
    print("="*80)
    print(f"Files fixed: {fixed_count}")
    print(f"Errors: {error_count}")
    print(f"Total processed: {len(EXTRACTOR_FILES)}")
    
    if fixed_count > 0:
        print(f"\nBackups saved with .original extension")
        print(f"\nYou can now run the extractors!")
        print(f"\nNext step: Run master_orchestrator_encoding_fixed.py")
    
    input("\nPress ENTER to exit...")

if __name__ == "__main__":
    main()