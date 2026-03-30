import win32com.shell
from win32com.shell import shell
from win32com.shell import shellcon
  # Explicit import

def get_desktop_folder():
    """
    Retrieves the desktop folder path using alternative methods.
    """
    desktop_path = shell.SHGetSpecialFolderPath(0, shellcon.CSIDL_DESKTOP)
    if desktop_path:
        return desktop_path
    else:
        # Fallback option using environment variables
        return os.path.expandvars("%USERPROFILE%\\Desktop")
# Example usage
desktop_folder_path = get_desktop_folder()
print(f"Desktop folder path: {desktop_folder_path}")
