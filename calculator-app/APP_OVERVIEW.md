# Calculator App - Visual Overview

## App Design

### Color Palette
The app uses a professional blue and white color scheme:

- **Primary Color**: Blue (#2196F3) - Used for operation buttons
- **Background**: White (#FFFFFF) - Clean, modern look
- **Display Background**: Light Blue (#E3F2FD) - Soft, easy on the eyes
- **Display Text**: Dark Blue (#1976D2) - High contrast for readability
- **Number Buttons**: Light Gray (#F5F5F5) - Subtle, non-distracting
- **Clear Button**: Red (#EF5350) - Attention-grabbing for reset action
- **Delete Button**: Orange (#FF7043) - Warning color for deletion
- **Equals Button**: Green (#4CAF50) - Positive action color

### Layout Structure

```
┌─────────────────────────────────────┐
│                                     │
│  ┌───────────────────────────────┐  │
│  │                               │  │
│  │      Display (Light Blue)     │  │
│  │         Result: 0             │  │
│  │                               │  │
│  └───────────────────────────────┘  │
│                                     │
│  ┌─────────┬─────┬─────┬─────────┐  │
│  │    C    │  ⌫  │  ÷  │         │  │
│  │  (Red)  │(Org)│(Blue)         │  │
│  └─────────┴─────┴─────┴─────────┘  │
│                                     │
│  ┌─────┬─────┬─────┬─────────────┐  │
│  │  7  │  8  │  9  │      ×      │  │
│  │     │     │     │   (Blue)    │  │
│  └─────┴─────┴─────┴─────────────┘  │
│                                     │
│  ┌─────┬─────┬─────┬─────────────┐  │
│  │  4  │  5  │  6  │      -      │  │
│  │     │     │     │   (Blue)    │  │
│  └─────┴─────┴─────┴─────────────┘  │
│                                     │
│  ┌─────┬─────┬─────┬─────────────┐  │
│  │  1  │  2  │  3  │      +      │  │
│  │     │     │     │   (Blue)    │  │
│  └─────┴─────┴─────┴─────────────┘  │
│                                     │
│  ┌───────────┬─────┬─────────────┐  │
│  │     0     │  .  │      =      │  │
│  │           │     │   (Green)   │  │
│  └───────────┴─────┴─────────────┘  │
│                                     │
└─────────────────────────────────────┘
```

## Features

### Calculator Operations
1. **Basic Arithmetic**
   - Addition (+)
   - Subtraction (-)
   - Multiplication (×)
   - Division (÷)

2. **Input Controls**
   - Numbers 0-9
   - Decimal point (.)
   - Clear all (C)
   - Delete last digit (⌫)

3. **Display**
   - Large, easy-to-read numbers
   - Light blue background for reduced eye strain
   - Dark blue text for high contrast
   - Rounded corners for modern aesthetic

### UI/UX Features
- **Rounded Buttons**: All buttons have 16dp rounded corners
- **Elevation**: Buttons have subtle shadows for depth
- **Responsive**: Buttons provide visual feedback on press
- **Spacing**: 12dp spacing between buttons for easy tapping
- **Large Touch Targets**: 70dp height buttons for accessibility
- **Bold Typography**: Clear, readable text at 28sp for buttons, 48sp for display

## Technical Implementation

### Architecture
- **MVVM Pattern**: Separation of concerns with ViewModel
- **Jetpack Compose**: Modern declarative UI
- **Material Design 3**: Latest design system
- **State Management**: Reactive UI updates with Compose state

### Key Components
1. **MainActivity.kt**: Entry point, sets up Compose
2. **CalculatorViewModel.kt**: Business logic and state management
3. **CalculatorScreen.kt**: UI layout and button grid
4. **CalculatorTheme.kt**: Color scheme and theming

## Building and Running

### Using Android Studio
1. Open the `calculator-app` folder in Android Studio
2. Wait for Gradle sync
3. Click Run (Shift+F10)
4. Select an emulator or connected device

### Command Line
```bash
cd calculator-app
./gradlew assembleDebug
```

The app will be built and ready to install on any Android device running Android 7.0 (API 24) or higher.
