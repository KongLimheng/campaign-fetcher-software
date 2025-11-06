import PyInstaller.__main__


def build_fixed_executable():
    """Build fixed executable with proper configuration"""

    args = [
        'uiv5.py',  # Your main script
        '--name=CampaignData',
        '--onefile',
        '--windowed',
        # '--icon=icon.ico',
        '--add-data=modern_scheduler_config.json;.',
        "--hidden-import=customtkinter",
        "--hidden-import=pystray",
        "--hidden-import=psutil",
        "--hidden-import=winshell",
        "--hidden-import=win32com.client",
        '--hidden-import=importlib',
        '--hidden-import=subprocess',
        '--hidden-import=time',
        "--hidden-import=PIL._tkinter_finder",
        "--hidden-import=PIL._imagingtk",
        "--hidden-import=PIL._imaging",
        "--hidden-import=PIL.ImageDraw",
        "--hidden-import=PIL.Image",
        "--hidden-import=PIL.PngImagePlugin",
        "--hidden-import=PIL.JpegImagePlugin",
        '--clean',
        '--collect-all=pillow',
        '--noconfirm'
    ]

    print("Building fixed executable...")
    PyInstaller.__main__.run(args)


if __name__ == "__main__":
    build_fixed_executable()
