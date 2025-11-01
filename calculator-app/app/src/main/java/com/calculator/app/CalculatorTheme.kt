package com.calculator.app

import androidx.compose.foundation.isSystemInDarkTheme
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.lightColorScheme
import androidx.compose.runtime.Composable
import androidx.compose.ui.graphics.Color

private val LightColorScheme = lightColorScheme(
    primary = Color(0xFF2196F3),        // Blue
    onPrimary = Color.White,
    primaryContainer = Color(0xFFBBDEFB), // Light Blue
    onPrimaryContainer = Color(0xFF0D47A1), // Dark Blue
    secondary = Color(0xFF64B5F6),      // Light Blue
    onSecondary = Color.White,
    background = Color.White,
    onBackground = Color(0xFF212121),   // Dark Gray
    surface = Color.White,
    onSurface = Color(0xFF212121),
    surfaceVariant = Color(0xFFF5F5F5), // Light Gray
    onSurfaceVariant = Color(0xFF424242)
)

@Composable
fun CalculatorTheme(
    darkTheme: Boolean = isSystemInDarkTheme(),
    content: @Composable () -> Unit
) {
    MaterialTheme(
        colorScheme = LightColorScheme,
        content = content
    )
}
