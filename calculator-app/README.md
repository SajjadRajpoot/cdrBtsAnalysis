# Calculator App

A modern Android calculator application built with Kotlin and Jetpack Compose, featuring a beautiful blue and white color scheme.

## Features

- **Basic Arithmetic Operations**: Addition, subtraction, multiplication, and division
- **Decimal Support**: Perform calculations with decimal numbers
- **Clear Function**: Reset the calculator with the C button
- **Delete Function**: Remove the last digit with the backspace (⌫) button
- **Modern UI**: Built with Jetpack Compose and Material Design 3
- **Blue & White Theme**: Clean, professional color scheme with blue accents

## Technical Stack

- **Language**: Kotlin
- **UI Framework**: Jetpack Compose
- **Architecture**: MVVM (Model-View-ViewModel)
- **Minimum SDK**: 24 (Android 7.0)
- **Target SDK**: 34 (Android 14)

## Project Structure

```
calculator-app/
├── app/
│   ├── build.gradle.kts
│   └── src/
│       └── main/
│           ├── AndroidManifest.xml
│           ├── java/com/calculator/app/
│           │   ├── MainActivity.kt
│           │   ├── CalculatorViewModel.kt
│           │   ├── CalculatorScreen.kt
│           │   └── CalculatorTheme.kt
│           └── res/
│               └── values/
│                   ├── strings.xml
│                   └── themes.xml
├── build.gradle.kts
├── settings.gradle.kts
└── gradle.properties
```

## Building the App

### Prerequisites

- Android Studio (latest version recommended)
- JDK 8 or higher
- Android SDK with API level 34

### Steps to Build

1. Open Android Studio
2. Select "Open an Existing Project"
3. Navigate to the `calculator-app` directory
4. Wait for Gradle sync to complete
5. Click "Run" or press Shift+F10 to build and run the app

### Command Line Build

```bash
cd calculator-app
./gradlew assembleDebug
```

The APK will be generated at: `app/build/outputs/apk/debug/app-debug.apk`

## Color Scheme

- **Primary Blue**: #2196F3 (Material Blue 500)
- **Light Blue**: #E3F2FD (Display background)
- **Dark Blue**: #1976D2 (Display text)
- **White**: #FFFFFF (Background)
- **Light Gray**: #F5F5F5 (Number buttons)
- **Red**: #EF5350 (Clear button)
- **Orange**: #FF7043 (Delete button)
- **Green**: #4CAF50 (Equals button)

## Usage

1. Tap number buttons (0-9) to enter numbers
2. Tap operation buttons (+, -, ×, ÷) to select an operation
3. Tap = to calculate the result
4. Tap C to clear all
5. Tap ⌫ to delete the last digit
6. Tap . to add a decimal point

## License

This project is open source and available for educational purposes.
