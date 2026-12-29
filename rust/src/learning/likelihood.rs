//! Log likelihood of the training data, shared by GLA and NHG.
//!
//! Ports VB6 `Module1.bas:CalculateLogLikelihood`.

use crate::tableau::Tableau;

/// Probability substituted for an attested candidate predicted at exactly zero
/// (per Zuraw and Hayes 2017, as in VB6).
pub(crate) const ZERO_PROBABILITY_SUBSTITUTE: f64 = 0.001;

/// Line VB6 prints (after the log likelihood) when the substitution was needed.
pub(crate) const ZERO_PROBABILITY_CAUTION: &str = "Caution:  there were attested values assigned zero probability. To enable likelihood calculation, these were assigned the probability 0.001 by convention.";

/// Result of [`calculate_log_likelihood`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct LogLikelihood {
    /// Sum over candidates with positive frequency of frequency x ln(probability).
    pub value: f64,
    /// True if some attested candidate had predicted probability 0 and was
    /// replaced by [`ZERO_PROBABILITY_SUBSTITUTE`].
    pub includes_zero_probability: bool,
}

/// Log likelihood of the data. `predicted[form][candidate]` holds predicted
/// probabilities; a zero for an attested candidate is replaced by 0.001.
pub(crate) fn calculate_log_likelihood(tableau: &Tableau, predicted: &[Vec<f64>]) -> LogLikelihood {
    let mut result = LogLikelihood {
        value: 0.0,
        includes_zero_probability: false,
    };
    for (form, probs) in tableau.forms.iter().zip(predicted) {
        for (cand, &pred) in form.candidates.iter().zip(probs) {
            if cand.frequency > 0.0 {
                let probability = if pred == 0.0 {
                    result.includes_zero_probability = true;
                    ZERO_PROBABILITY_SUBSTITUTE
                } else {
                    pred
                };
                result.value += cand.frequency * probability.ln();
            }
        }
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn zero_predicted_attested_candidate_uses_point_001() {
        let tableau = Tableau::parse("\t\t\tC1\n\t\t\tC1\na\tx\t3\t\n\ty\t1\t1\n").unwrap();
        let predicted = vec![vec![1.0, 0.0]];
        let ll = calculate_log_likelihood(&tableau, &predicted);
        assert!(ll.includes_zero_probability);
        assert!((ll.value - 0.001_f64.ln()).abs() < 1e-12);
    }
}
