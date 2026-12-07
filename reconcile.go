// Package spcreconciler provides deterministic arithmetic reconciliation and
// Cp/Cpk capability helpers for manufacturing SPC inspection tables extracted
// from scanned CMM printouts and AS9102 Form 3 packets into CSV or Excel.
package spcreconciler

import "math"

// CharacteristicRow represents a single dimensional inspection row imported
// from an OCR-converted spreadsheet or CSV export.
type CharacteristicRow struct {
	ID               string
	Nominal          float64
	USL              float64
	LSL              float64
	Measured         float64
	PrintedDeviation float64
}

// DeviationMismatch reports whether (Measured - Nominal) differs from the
// OCR-extracted PrintedDeviation by more than epsilon, catching silent minus
// sign loss or decimal shifts.
func DeviationMismatch(row CharacteristicRow, epsilon float64) bool {
	calcDev := row.Measured - row.Nominal
	return math.Abs(calcDev-row.PrintedDeviation) > epsilon
}

// InTolerance reports whether Measured lies inclusively within [LSL, USL].
func InTolerance(row CharacteristicRow) bool {
	return row.Measured >= row.LSL && row.Measured <= row.USL
}

// CapabilityIndices computes sample mean, sample standard deviation (ddof=1),
// Cp, and Cpk for a slice of verified numeric measurements.
func CapabilityIndices(values []float64, lsl, usl float64) (mean, stddev, cp, cpk float64) {
	n := float64(len(values))
	if n < 2 {
		return 0, 0, 0, 0
	}
	var sum float64
	for _, v := range values {
		sum += v
	}
	mean = sum / n
	var sq float64
	for _, v := range values {
		d := v - mean
		sq += d * d
	}
	stddev = math.Sqrt(sq / (n - 1))
	if stddev == 0 {
		return mean, 0, 0, 0
	}
	cp = (usl - lsl) / (6.0 * stddev)
	cpu := (usl - mean) / (3.0 * stddev)
	cpl := (mean - lsl) / (3.0 * stddev)
	cpk = math.Min(cpu, cpl)
	return mean, stddev, cp, cpk
}
