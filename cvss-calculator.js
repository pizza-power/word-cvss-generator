/**
 * CVSS v3.1 Base Score Calculator
 * Implements the official FIRST CVSS v3.1 specification
 * https://www.first.org/cvss/v3.1/specification-document
 */

const CVSSCalculator = {
    /**
     * Calculate CVSS v3.1 Base Score
     * @param {Object} metrics - Object containing all 8 base metrics
     * @returns {Object} - { baseScore: number, vectorString: string }
     */
    calculate: function(metrics) {
        const { av, ac, pr, ui, s, c, i, a } = metrics;
        
        console.log('CVSSCalculator.calculate called with:', metrics);
        
        // Validate all metrics are provided
        if (!av || !ac || !pr || !ui || !s || !c || !i || !a) {
            throw new Error('All CVSS metrics must be provided');
        }

        // Build vector string
        const vectorString = `AV:${av}/AC:${ac}/PR:${pr}/UI:${ui}/S:${s}/C:${c}/I:${i}/A:${a}`;
        console.log('Vector string:', vectorString);

        // Calculate Impact Sub Score (ISC)
        const isc = this.calculateImpactSubScore(c, i, a, s);
        console.log('ISC (Impact Sub Score):', isc);

        // Calculate Impact
        // For Changed Scope, we need ISCBase to calculate ISCmodified
        const iscBase = this.calculateISCBase(c, i, a);
        const impact = this.calculateImpact(isc, s, iscBase);
        console.log('Impact:', impact);

        // Calculate Exploitability (PR depends on Scope)
        const exploitability = this.calculateExploitability(av, ac, pr, ui, s);
        console.log('Exploitability:', exploitability);

        // Calculate Base Score
        let baseScore;
        if (impact <= 0) {
            baseScore = 0;
            console.log('Impact <= 0, setting baseScore to 0');
        } else if (s === 'U') {
            // Unchanged Scope
            baseScore = Math.min(impact + exploitability, 10);
            console.log('Unchanged scope, baseScore = min(', impact + exploitability, ', 10) =', baseScore);
        } else {
            // Changed Scope
            baseScore = Math.min(1.08 * (impact + exploitability), 10);
            console.log('Changed scope, baseScore = min(1.08 *', impact + exploitability, ', 10) =', baseScore);
        }

        // Round UP to 1 decimal place (CVSS v3.1 specification requirement)
        // "Round up" is defined as the smallest number, specified to one decimal place, 
        // that is equal to or higher than its input
        baseScore = Math.ceil(baseScore * 10) / 10;
        console.log('Final baseScore (rounded up):', baseScore);

        return {
            baseScore: baseScore,
            vectorString: vectorString
        };
    },

    /**
     * Calculate ISCBase (used for both ISC and Impact calculations)
     */
    calculateISCBase: function(c, i, a) {
        const cValue = this.getConfidentialityValue(c);
        const iValue = this.getIntegrityValue(i);
        const aValue = this.getAvailabilityValue(a);
        return 1 - ((1 - cValue) * (1 - iValue) * (1 - aValue));
    },

    /**
     * Calculate Impact Sub Score (ISC)
     */
    calculateImpactSubScore: function(c, i, a, s) {
        const iscBase = this.calculateISCBase(c, i, a);
        
        if (s === 'U') {
            return 6.42 * iscBase;
        } else {
            return 7.52 * (iscBase - 0.029) - 3.25 * Math.pow(iscBase - 0.02, 15);
        }
    },

    /**
     * Calculate Impact
     * For Changed Scope, ISCmodified = min(0.915, ISCBase) not ISC
     */
    calculateImpact: function(isc, s, iscBase) {
        if (s === 'U') {
            return isc;
        } else {
            // For Changed Scope, ISCmodified = min(0.915, ISCBase)
            // NOT min(0.915, ISC) - this is the key difference!
            const iscModified = Math.min(0.915, iscBase || 0.915);
            return 7.52 * (iscModified - 0.029) - 3.25 * Math.pow(iscModified * 0.9731 - 0.02, 13);
        }
    },

    /**
     * Calculate Exploitability
     * PR value depends on Scope in CVSS v3.1
     */
    calculateExploitability: function(av, ac, pr, ui, s) {
        const avValue = this.getAttackVectorValue(av);
        const acValue = this.getAttackComplexityValue(ac);
        const prValue = this.getPrivilegesRequiredValueWithScope(pr, s);
        const uiValue = this.getUserInteractionValue(ui);

        return 8.22 * avValue * acValue * prValue * uiValue;
    },

    /**
     * Get Confidentiality value
     */
    getConfidentialityValue: function(c) {
        const values = { 'N': 0, 'L': 0.22, 'H': 0.56 };
        return values[c] || 0;
    },

    /**
     * Get Integrity value
     */
    getIntegrityValue: function(i) {
        const values = { 'N': 0, 'L': 0.22, 'H': 0.56 };
        return values[i] || 0;
    },

    /**
     * Get Availability value
     */
    getAvailabilityValue: function(a) {
        const values = { 'N': 0, 'L': 0.22, 'H': 0.56 };
        return values[a] || 0;
    },

    /**
     * Get Attack Vector value
     */
    getAttackVectorValue: function(av) {
        const values = { 'N': 0.85, 'A': 0.62, 'L': 0.55, 'P': 0.2 };
        return values[av] || 0;
    },

    /**
     * Get Attack Complexity value
     */
    getAttackComplexityValue: function(ac) {
        const values = { 'L': 0.77, 'H': 0.44 };
        return values[ac] || 0;
    },


    /**
     * Get User Interaction value
     */
    getUserInteractionValue: function(ui) {
        const values = { 'N': 0.85, 'R': 0.62 };
        return values[ui] || 0;
    },

    /**
     * Get scope-aware Privileges Required value
     * PR values differ based on Scope in CVSS v3.1
     */
    getPrivilegesRequiredValueWithScope: function(pr, s) {
        if (s === 'U') {
            // Unchanged Scope
            const values = { 'N': 0.85, 'L': 0.62, 'H': 0.27 };
            return values[pr] || 0;
        } else {
            // Changed Scope
            const values = { 'N': 0.85, 'L': 0.68, 'H': 0.50 };
            return values[pr] || 0;
        }
    }
};

