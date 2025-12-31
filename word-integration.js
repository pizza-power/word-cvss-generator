/**
 * Word Integration Module
 * Handles insertion of CVSS vector and score into Word document
 */

const WordIntegration = {
    /**
     * Insert CVSS vector as hyperlink at current cursor position
     * @param {string} vectorString - CVSS vector string (e.g., "AV:N/AC:L/PR:N/UI:N/S:U/C:L/I:L/A:L")
     * @param {number} baseScore - CVSS base score
     * @returns {Promise} - Resolves when insertion is complete
     */
    insertVector: function(vectorString, baseScore) {
        return Word.run(function(context) {
            // Get the current selection
            const selection = context.document.getSelection();
            
            // Insert "Vector: " text first
            selection.insertText('Vector: ', Word.InsertLocation.replace);
            
            // Move selection to after "Vector: "
            selection.collapse(Word.CollapseDirection.end);
            
            // Insert the vector string as hyperlink
            const nistUrl = `https://nvd.nist.gov/vuln-metrics/cvss/v3-calculator?vector=${vectorString}&version=3.1`;
            
            const hyperlink = selection.insertHyperlink(vectorString, nistUrl, {
                insertLocation: Word.InsertLocation.replace
            });
            
            // Return a promise to indicate completion
            return context.sync().then(function() {
                return Promise.resolve();
            });
        }).catch(function(error) {
            console.error('Error inserting vector:', error);
            throw new Error('Failed to insert CVSS vector: ' + error.message);
        });
    },

    /**
     * Insert CVSS vector at current cursor position with prefix
     * This version inserts "Vector: " followed by the hyperlinked vector
     */
    insertVectorWithPrefix: function(vectorString) {
        console.log('WordIntegration.insertVectorWithPrefix called with:', vectorString);
        
        if (typeof Word === 'undefined') {
            return Promise.reject(new Error('Word API is not available'));
        }
        
        return Word.run(function(context) {
            console.log('Word.run context created');
            const selection = context.document.getSelection();
            const range = selection.getRange();
            
            // Build the NIST URL
            const nistUrl = `https://nvd.nist.gov/vuln-metrics/cvss/v3-calculator?vector=${vectorString}&version=3.1`;
            console.log('Creating hyperlink to:', nistUrl);
            
            // Insert "Vector: " followed by hyperlink with link icon, using Cambria 11pt font styling
            // Using ↗ (U+2197) as link icon
            const htmlContent = `<span style="font-family: Cambria; font-size: 11pt;">Vector: <a href="${nistUrl}">${vectorString} ↗</a></span>`;
            range.insertHtml(htmlContent, Word.InsertLocation.replace);
            
            return context.sync().then(function() {
                console.log('Sync completed - insertion successful');
            });
        }).catch(function(error) {
            console.error('Error inserting vector:', error);
            console.error('Error details:', JSON.stringify(error, null, 2));
            let errorMessage = 'Failed to insert CVSS vector';
            if (error.message) {
                errorMessage += ': ' + error.message;
            } else if (error.errorLocation) {
                errorMessage += ': ' + error.errorLocation;
            }
            throw new Error(errorMessage);
        });
    }
};

