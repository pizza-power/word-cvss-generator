/**
 * Task Pane JavaScript
 * Main controller for the CVSS Calculator add-in
 */

Office.onReady(function(info) {
    if (info.host === Office.HostType.Word) {
        // Initialize immediately if DOM is ready, otherwise wait
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', initializeAddIn);
        } else {
            initializeAddIn();
        }
    } else {
        console.error('This add-in only works in Word');
    }
});

function initializeAddIn() {
    console.log('Initializing CVSS Calculator add-in...');
    
    // Check if modules are loaded
    if (typeof CVSSCalculator === 'undefined') {
        console.error('CVSSCalculator module not loaded');
    }
    if (typeof WordIntegration === 'undefined') {
        console.error('WordIntegration module not loaded');
    }
    
    const insertButton = document.getElementById('insert-button');
    const form = document.getElementById('cvss-form');
    const errorMessage = document.getElementById('error-message');
    const resultDisplay = document.getElementById('result-display');
    const baseScoreDisplay = document.getElementById('base-score');
    const vectorStringDisplay = document.getElementById('vector-string');
    const copyScoreButton = document.getElementById('copy-score-button');
    const copyVectorButton = document.getElementById('copy-vector-button');

    if (!insertButton || !form || !errorMessage || !resultDisplay || !baseScoreDisplay || !vectorStringDisplay) {
        console.error('Required DOM elements not found');
        return;
    }

    // Handle form submission
    insertButton.addEventListener('click', function() {
        handleInsert();
    });

    // Update calculation on metric change
    const metricSelects = document.querySelectorAll('.form-control');
    metricSelects.forEach(function(select) {
        select.addEventListener('change', function() {
            updateCalculation();
        });
    });
    
    // Run initial calculation if metrics are already selected (e.g., after reload)
    setTimeout(function() {
        updateCalculation();
    }, 100);

    // Copy button handlers
    if (copyScoreButton) {
        copyScoreButton.addEventListener('click', function() {
            const score = baseScoreDisplay ? baseScoreDisplay.textContent : '';
            if (score) {
                copyToClipboard(score);
                showTemporaryMessage(copyScoreButton, 'Copied!');
            }
        });
    }

    if (copyVectorButton) {
        copyVectorButton.addEventListener('click', function() {
            const vector = vectorStringDisplay ? vectorStringDisplay.textContent : '';
            if (vector) {
                copyToClipboard(vector);
                showTemporaryMessage(copyVectorButton, 'Copied!');
            }
        });
    }

    function copyToClipboard(text) {
        // Create a temporary textarea element
        const textarea = document.createElement('textarea');
        textarea.value = text;
        textarea.style.position = 'fixed';
        textarea.style.opacity = '0';
        document.body.appendChild(textarea);
        textarea.select();
        try {
            document.execCommand('copy');
        } catch (err) {
            console.error('Failed to copy:', err);
        }
        document.body.removeChild(textarea);
    }

    function showTemporaryMessage(button, message) {
        const originalText = button.innerHTML;
        button.innerHTML = message;
        button.style.backgroundColor = '#dff6dd';
        setTimeout(function() {
            button.innerHTML = originalText;
            button.style.backgroundColor = '';
        }, 1000);
    }

    function updateCalculation() {
        const metrics = getMetricsFromForm();
        console.log('updateCalculation called with metrics:', metrics);
        
        // Check if all metrics are selected
        const allSelected = Object.values(metrics).every(function(value) {
            return value !== '';
        });

        if (allSelected) {
            try {
                if (typeof CVSSCalculator === 'undefined') {
                    console.error('CVSSCalculator is not defined');
                    showError('CVSS Calculator module not loaded');
                    return;
                }
                console.log('Calling CVSSCalculator.calculate with:', metrics);
                
                const result = CVSSCalculator.calculate(metrics);
                console.log('Calculation result:', result);
                console.log('Base score:', result.baseScore);
                console.log('Vector string:', result.vectorString);
                
                if (baseScoreDisplay) {
                    baseScoreDisplay.textContent = result.baseScore.toFixed(1);
                    console.log('Updated baseScoreDisplay to:', result.baseScore.toFixed(1));
                } else {
                    console.error('baseScoreDisplay element not found');
                }
                
                if (vectorStringDisplay) {
                    vectorStringDisplay.textContent = result.vectorString;
                } else {
                    console.error('vectorStringDisplay element not found');
                }
                
                if (resultDisplay) {
                    resultDisplay.style.display = 'block';
                }
                if (errorMessage) {
                    errorMessage.style.display = 'none';
                }
            } catch (error) {
                console.error('Calculation error:', error);
                console.error('Error stack:', error.stack);
                showError(error.message);
            }
        } else {
            console.log('Not all metrics selected, hiding result display');
            resultDisplay.style.display = 'none';
        }
    }

    function getMetricsFromForm() {
        return {
            av: document.getElementById('av').value,
            ac: document.getElementById('ac').value,
            pr: document.getElementById('pr').value,
            ui: document.getElementById('ui').value,
            s: document.getElementById('s').value,
            c: document.getElementById('c').value,
            i: document.getElementById('i').value,
            a: document.getElementById('a').value
        };
    }

    function handleInsert() {
        // Hide previous errors
        errorMessage.style.display = 'none';
        errorMessage.textContent = '';

        // Get metrics from form
        const metrics = getMetricsFromForm();

        // Validate all metrics are selected
        const missingMetrics = [];
        Object.keys(metrics).forEach(function(key) {
            if (!metrics[key]) {
                const label = document.querySelector(`label[for="${key}"]`).textContent;
                missingMetrics.push(label);
            }
        });

        if (missingMetrics.length > 0) {
            showError('Please select all CVSS metrics: ' + missingMetrics.join(', '));
            return;
        }

        // Calculate CVSS score and vector
        let result;
        try {
            if (typeof CVSSCalculator === 'undefined') {
                throw new Error('CVSS Calculator module not loaded');
            }
            result = CVSSCalculator.calculate(metrics);
            console.log('Calculation result:', result);
        } catch (error) {
            console.error('Calculation error:', error);
            showError('Calculation error: ' + error.message);
            return;
        }

        // Insert into Word document
        if (typeof WordIntegration === 'undefined') {
            console.error('WordIntegration is not defined');
            showError('Word Integration module not loaded');
            return;
        }

        console.log('Inserting vector:', result.vectorString);
        WordIntegration.insertVectorWithPrefix(result.vectorString)
            .then(function() {
                console.log('Vector inserted successfully');
                showSuccess('CVSS vector inserted successfully!');
                // Update display
                baseScoreDisplay.textContent = result.baseScore.toFixed(1);
                vectorStringDisplay.textContent = result.vectorString;
                resultDisplay.style.display = 'block';
            })
            .catch(function(error) {
                console.error('Insert error:', error);
                showError('Failed to insert vector: ' + error.message);
            });
    }

    function showError(message) {
        console.error('Error:', message);
        if (errorMessage) {
            errorMessage.textContent = message;
            errorMessage.style.display = 'block';
        }
        if (resultDisplay) {
            resultDisplay.style.display = 'none';
        }
    }

    function showSuccess(message) {
        // Create or update success message
        let successMsg = document.getElementById('success-message');
        if (!successMsg) {
            successMsg = document.createElement('div');
            successMsg.id = 'success-message';
            successMsg.className = 'success-message';
            errorMessage.parentNode.insertBefore(successMsg, errorMessage.nextSibling);
        }
        successMsg.textContent = message;
        successMsg.style.display = 'block';
        
        // Hide after 3 seconds
        setTimeout(function() {
            successMsg.style.display = 'none';
        }, 3000);
    }
}

