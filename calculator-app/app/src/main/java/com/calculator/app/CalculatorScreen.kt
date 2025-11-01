package com.calculator.app

import androidx.compose.foundation.background
import androidx.compose.foundation.layout.*
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.material3.*
import androidx.compose.runtime.Composable
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp

@Composable
fun CalculatorScreen(viewModel: CalculatorViewModel) {
    Column(
        modifier = Modifier
            .fillMaxSize()
            .background(Color.White)
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        // Display
        DisplaySection(displayText = viewModel.displayText)
        
        Spacer(modifier = Modifier.height(8.dp))
        
        // Button Grid
        ButtonGrid(onButtonClick = viewModel::onButtonClick)
    }
}

@Composable
fun DisplaySection(displayText: String) {
    Card(
        modifier = Modifier
            .fillMaxWidth()
            .height(120.dp),
        shape = RoundedCornerShape(16.dp),
        colors = CardDefaults.cardColors(
            containerColor = Color(0xFFE3F2FD) // Very light blue
        ),
        elevation = CardDefaults.cardElevation(defaultElevation = 4.dp)
    ) {
        Box(
            modifier = Modifier
                .fillMaxSize()
                .padding(24.dp),
            contentAlignment = Alignment.CenterEnd
        ) {
            Text(
                text = displayText,
                fontSize = 48.sp,
                fontWeight = FontWeight.Bold,
                color = Color(0xFF1976D2), // Dark blue
                textAlign = TextAlign.End,
                maxLines = 1
            )
        }
    }
}

@Composable
fun ButtonGrid(onButtonClick: (String) -> Unit) {
    Column(
        modifier = Modifier.fillMaxWidth(),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        // Row 1: C, ⌫, ÷
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.spacedBy(12.dp)
        ) {
            CalculatorButton(
                text = "C",
                modifier = Modifier.weight(2f),
                backgroundColor = Color(0xFFEF5350), // Red
                textColor = Color.White,
                onClick = { onButtonClick("C") }
            )
            CalculatorButton(
                text = "⌫",
                modifier = Modifier.weight(1f),
                backgroundColor = Color(0xFFFF7043), // Orange
                textColor = Color.White,
                onClick = { onButtonClick("⌫") }
            )
            CalculatorButton(
                text = "÷",
                modifier = Modifier.weight(1f),
                backgroundColor = Color(0xFF2196F3), // Blue
                textColor = Color.White,
                onClick = { onButtonClick("÷") }
            )
        }
        
        // Row 2: 7, 8, 9, ×
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.spacedBy(12.dp)
        ) {
            CalculatorButton("7", Modifier.weight(1f), onClick = { onButtonClick("7") })
            CalculatorButton("8", Modifier.weight(1f), onClick = { onButtonClick("8") })
            CalculatorButton("9", Modifier.weight(1f), onClick = { onButtonClick("9") })
            CalculatorButton(
                text = "×",
                modifier = Modifier.weight(1f),
                backgroundColor = Color(0xFF2196F3),
                textColor = Color.White,
                onClick = { onButtonClick("×") }
            )
        }
        
        // Row 3: 4, 5, 6, -
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.spacedBy(12.dp)
        ) {
            CalculatorButton("4", Modifier.weight(1f), onClick = { onButtonClick("4") })
            CalculatorButton("5", Modifier.weight(1f), onClick = { onButtonClick("5") })
            CalculatorButton("6", Modifier.weight(1f), onClick = { onButtonClick("6") })
            CalculatorButton(
                text = "-",
                modifier = Modifier.weight(1f),
                backgroundColor = Color(0xFF2196F3),
                textColor = Color.White,
                onClick = { onButtonClick("-") }
            )
        }
        
        // Row 4: 1, 2, 3, +
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.spacedBy(12.dp)
        ) {
            CalculatorButton("1", Modifier.weight(1f), onClick = { onButtonClick("1") })
            CalculatorButton("2", Modifier.weight(1f), onClick = { onButtonClick("2") })
            CalculatorButton("3", Modifier.weight(1f), onClick = { onButtonClick("3") })
            CalculatorButton(
                text = "+",
                modifier = Modifier.weight(1f),
                backgroundColor = Color(0xFF2196F3),
                textColor = Color.White,
                onClick = { onButtonClick("+") }
            )
        }
        
        // Row 5: 0, ., =
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.spacedBy(12.dp)
        ) {
            CalculatorButton("0", Modifier.weight(2f), onClick = { onButtonClick("0") })
            CalculatorButton(".", Modifier.weight(1f), onClick = { onButtonClick(".") })
            CalculatorButton(
                text = "=",
                modifier = Modifier.weight(1f),
                backgroundColor = Color(0xFF4CAF50), // Green
                textColor = Color.White,
                onClick = { onButtonClick("=") }
            )
        }
    }
}

@Composable
fun CalculatorButton(
    text: String,
    modifier: Modifier = Modifier,
    backgroundColor: Color = Color(0xFFF5F5F5), // Light gray for number buttons
    textColor: Color = Color(0xFF212121), // Dark gray text
    onClick: () -> Unit
) {
    Button(
        onClick = onClick,
        modifier = modifier.height(70.dp),
        shape = RoundedCornerShape(16.dp),
        colors = ButtonDefaults.buttonColors(
            containerColor = backgroundColor,
            contentColor = textColor
        ),
        elevation = ButtonDefaults.buttonElevation(
            defaultElevation = 4.dp,
            pressedElevation = 8.dp
        )
    ) {
        Text(
            text = text,
            fontSize = 28.sp,
            fontWeight = FontWeight.Bold
        )
    }
}
