package com.calculator.app

import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.setValue
import androidx.lifecycle.ViewModel

class CalculatorViewModel : ViewModel() {
    var displayText by mutableStateOf("0")
        private set
    
    private var currentNumber = ""
    private var previousNumber = ""
    private var operation: Operation? = null
    private var shouldResetDisplay = false

    fun onButtonClick(button: String) {
        when (button) {
            in "0".."9" -> onNumberClick(button)
            "." -> onDecimalClick()
            "+", "-", "×", "÷" -> onOperationClick(button)
            "=" -> onEqualsClick()
            "C" -> onClearClick()
            "⌫" -> onDeleteClick()
        }
    }

    private fun onNumberClick(number: String) {
        if (shouldResetDisplay) {
            currentNumber = number
            shouldResetDisplay = false
        } else {
            if (currentNumber == "0") {
                currentNumber = number
            } else {
                currentNumber += number
            }
        }
        displayText = currentNumber
    }

    private fun onDecimalClick() {
        if (shouldResetDisplay) {
            currentNumber = "0."
            shouldResetDisplay = false
        } else if (!currentNumber.contains(".")) {
            currentNumber = if (currentNumber.isEmpty()) "0." else "$currentNumber."
        }
        displayText = currentNumber
    }

    private fun onOperationClick(op: String) {
        if (currentNumber.isNotEmpty()) {
            if (previousNumber.isNotEmpty() && operation != null) {
                calculate()
            }
            previousNumber = currentNumber
            currentNumber = ""
            operation = when (op) {
                "+" -> Operation.ADD
                "-" -> Operation.SUBTRACT
                "×" -> Operation.MULTIPLY
                "÷" -> Operation.DIVIDE
                else -> null
            }
            shouldResetDisplay = true
        }
    }

    private fun onEqualsClick() {
        if (previousNumber.isNotEmpty() && currentNumber.isNotEmpty() && operation != null) {
            calculate()
            operation = null
            previousNumber = ""
            shouldResetDisplay = true
        }
    }

    private fun calculate() {
        val prev = previousNumber.toDoubleOrNull() ?: return
        val current = currentNumber.toDoubleOrNull() ?: return
        
        val result = when (operation) {
            Operation.ADD -> prev + current
            Operation.SUBTRACT -> prev - current
            Operation.MULTIPLY -> prev * current
            Operation.DIVIDE -> {
                if (current == 0.0) {
                    displayText = "Error"
                    currentNumber = ""
                    previousNumber = ""
                    operation = null
                    return
                }
                prev / current
            }
            null -> return
        }
        
        currentNumber = if (result % 1.0 == 0.0) {
            result.toLong().toString()
        } else {
            result.toString()
        }
        displayText = currentNumber
    }

    private fun onClearClick() {
        currentNumber = ""
        previousNumber = ""
        operation = null
        displayText = "0"
        shouldResetDisplay = false
    }

    private fun onDeleteClick() {
        if (currentNumber.isNotEmpty()) {
            currentNumber = currentNumber.dropLast(1)
            displayText = if (currentNumber.isEmpty()) "0" else currentNumber
        }
    }

    enum class Operation {
        ADD, SUBTRACT, MULTIPLY, DIVIDE
    }
}
