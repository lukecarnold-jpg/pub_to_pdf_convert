# Windows 11 UI Upgrade Guide

## Overview
The Publisher to PDF Converter has been upgraded with a modern Windows 11 Fluent Design aesthetic. The UI now features:

- **Modern Theme**: Uses `ttkbootstrap` library for native Windows 11 styling
- **Enhanced Tooltips**: Dark-themed tooltips with Windows 11 color scheme
- **Improved Layout**: Better spacing and padding for a more spacious, modern feel
- **Better Typography**: Uses Segoe UI font (Windows 11 standard) where applicable
- **Icon Buttons**: Action buttons now include Unicode symbols (▶, ⏸, ⏹, 🌓) for visual clarity
- **Fluent Design Colors**: Dark color scheme matching Windows 11 dark mode (#1e1e1e, #2d2d2d)

## What's Changed

### Dependencies
- Added: `ttkbootstrap>=1.6.1` for modern themed controls
- Added: `sv-ttk` as an optional fallback modern theme

### UI Improvements

#### 1. **Color Scheme**
- Dark background (#1e1e1e) - Windows 11 theme color
- Modern tooltip styling with dark background and light text
- Consistent color palette throughout the application

#### 2. **Layout & Spacing**
- Increased padding from 12px to 16px for the main frame
- Better visual separation between sections with improved margins
- Refined button spacing and alignment
- More generous padding in label frames (12px instead of 10px)

#### 3. **Typography**
- Log text now uses Consolas font for better code readability
- Tooltips use Segoe UI (Windows 11 standard font)
- Consistent font sizing throughout

#### 4. **Visual Enhancements**
- Action buttons now include Unicode icons:
  - ▶ Convert to PDF
  - ⏸ Pause
  - ⏹ Stop
  - 🌓 Theme
- Treeview status column centered for better alignment
- Larger minimum window size (1100x800) for better content visibility

#### 5. **Theme Support**
- Gracefully falls back to `sv_ttk` if `ttkbootstrap` is not available
- Theme toggle button actively cycles through available ttkbootstrap themes
- Supports multiple color themes through ttkbootstrap

## Installation

### Step 1: Update Dependencies
```bash
pip install -r requirements.txt
```

This will install:
- `pywin32` - Required for Microsoft Publisher COM automation
- `pyinstaller` - Required for building executables
- `ttkbootstrap>=1.6.1` - Modern themed tkinter components
- `sv-ttk` - Graceful fallback theme if ttkbootstrap is not present

### Step 2: Run the Application

#### From Command Line:
```bash
python main.py
```

#### Build Executable:
```bash
build_exe.bat
```

## Theme Options

If you want to use different themes, you can modify the application to use one of these themes:
- `darkly` - Modern dark theme (recommended for Windows 11)
- `flatly` - Clean, flat design light theme
- `litera` - Light theme with emphasis
- `minty` - Fresh, mint-colored theme
- `solar` - Solar-inspired dark theme
- `superhero` - Bold, superhero-themed dark

Clicking the **🌓 Theme** button in the app will cycle supported themes if `ttkbootstrap` is active, or toggle between light and dark modes if `sv-ttk` is active.

## Fallback Support

The application maintains backward compatibility:
- If `ttkbootstrap` is not installed, it gracefully falls back to `sv_ttk`
- If neither is available, it uses the standard tkinter theme
- All functionality remains intact regardless of which theming library is available

## Troubleshooting

### If ttkbootstrap fails to install:
```bash
pip install --upgrade pip setuptools
pip install ttkbootstrap
```

### If theme doesn't apply:
1. Ensure ttkbootstrap is installed: `pip list | grep ttkbootstrap`
2. Restart the application
3. Try deleting the Python cache: `py -m compileall -b --recompile`

### For Development/Testing:
```bash
# Run with debugging
python -u main.py
```

## Building Executable

The build process now includes ttkbootstrap by default:

```bash
# Run the build script
build_exe.bat

# Or manually with pyinstaller
pyinstaller pub_to_pdf_convert.spec
```

The `.spec` file is pre-configured with the necessary settings for building with the updated dependencies.

## Feature Comparison

| Feature | Before | After |
|---------|--------|-------|
| Theme | Basic sv_ttk dark | Modern Windows 11 ttkbootstrap |
| Tooltips | Light yellow (#ffffe0) | Dark (#1e1e1e) |
| Padding | 12px | 16px (main), 12px (frames) |
| Typography | Default font | Segoe UI in tooltips |
| Icons in Buttons | None | Unicode symbols |
| Window Size | 1080x760 | 1100x800 |
| Font (Log) | Default | Consolas 9pt |
| Status Column | Left-aligned | Center-aligned |

## File Changes

### Modified Files:
- `requirements.txt` - Added ttkbootstrap dependency
- `main.py` - Updated UI with Windows 11 styling

### Key Changes in main.py:
1. Import handling for ttkbootstrap with fallback to sv_ttk
2. Enhanced `ToolTip` class with Windows 11 colors
3. New methods in `PublisherPdfGui`:
   - `_apply_windows11_style()` - Sets color scheme
   - `_apply_ttkbootstrap_theme()` - Applies modern theme
4. Updated `_build_ui()` method with improved layout and icons
5. Enhanced `toggle_theme()` method with better feedback

## Performance

The upgrade does not impact application performance:
- Same threading model for conversions
- No additional external API calls
- Minimal memory overhead from new styling library
- All core Publisher-to-PDF conversion logic unchanged

## Future Enhancements

Potential improvements for future versions:
- Custom color theme selection UI
- Light/dark mode toggle that persists
- Custom accent colors matching Windows 11 theme
- Progress indicator animations
- Drag-and-drop file support with visual feedback

## Support

For issues or suggestions about the Windows 11 UI upgrade:
1. Check that all dependencies are installed: `pip show ttkbootstrap`
2. Try running with verbose output: `python -u main.py`
3. Check the log output in the application for any errors
