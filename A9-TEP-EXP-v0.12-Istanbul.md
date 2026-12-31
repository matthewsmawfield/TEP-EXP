# What Do Precision Tests of General Relativity Actually Measure?
**Matthew Lukin Smawfield**
Version: v0.12 (Istanbul)
First published: 31 December 2025 · Last updated: 31 December 2026
DOI: 10.5281/zenodo.18109760

---

## Abstract

Most high-precision tests of general relativity constrain reciprocity-even, largely local observables within single-metric frameworks. This leaves open a specific underdetermination between General Relativity (GR) and a class of two-metric disformal scalar-tensor modifications, exemplified here by the Temporal Equivalence Principle (TEP).

This paper formalizes a measurement taxonomy distinguishing gauge-invariant from convention-dependent observables and identifies six recurring scope limitations in the experimental canon: (1) two-way measurement dominance; (2) local/global conflation; (3) model-dependent calibration; (4) single-path multi-messenger constraints on differential propagation that do not directly test common-mode conformal clock-sector structure; (5) theory-laden data reduction; and (6) proximity-regime screening underdetermination in the tested configuration, whereby tests performed in high-acceleration environments probe only the screened regime where incremental field gradients are continuously suppressed, leaving the active-shear low-acceleration regime unexplored.

These characteristics do not diminish the experimental achievements but indicate that, in many cases, the tests primarily constrain parameter space within assumed frameworks rather than systematically discriminating between alternatives.

Discriminating observables—specifically loop asymmetries, spatial correlations, and proximity-regime screening transitions—are proposed, together with experimental configurations capable of resolving the underdetermination. Under Paper 0's unified local covariant $\sigma = 1$ Causal Area Reciprocity closure (which enforces exact Tolman-charge equality for compact stars so binary-pulsar dipole and triple-system Strong Equivalence Principle bounds pass by $54.7\times$ to $9.15\times 10^9\times$), even the minimal zero-parameter $B_{\rm eff} = 0$ reciprocal geometry already generates an irreducible CMB-dipole-locked closed-loop synchronization holonomy floor $|H_{\rm resid}^{(B=0)}| = 3.83\times 10^{-21}\ \mathrm{s}$ on the 2,000 km / $60^\circ$ reference loop and $5.08\times 10^{-21}$ to $1.51\times 10^{-20}\ \mathrm{s}$ across the proposed 20,000 km MEO $1{,}000\text{–}3{,}000\ \mathrm{km}$ triangles ($3.17\times 10^{-20}\ \mathrm{s}$ at $60^\circ$). Combined with the kinetically dressed chronometric disformal normalization anchored to the derived cosmic-drift scale $\Lambda_T = \sqrt{M_{\rm Pl}H_{\rm drift}/c} = 1.91\ \mathrm{meV}$ ($Z(\xi) = 1 + k\sqrt{\xi} + 2\xi$), the canonical unit coefficient $B_0 = +1$ clears Cassini solar conjunction ($B_0 \le 18.1$ Shapiro, $B_0 \le 498.3$ Doppler) and GW170817 ($B_0 \le 2.76$ Solar-circle, $B_0 \le 86.6$ halo path) while adding an independent solar-gradient-locked Earth–satellite closed-loop synchronization holonomy $|H_{\rm resid}| = 2.54\times 10^{-20}\ \mathrm{s}$ on the 2,000 km / $60^\circ$ reference loop ($1.27\times 10^{-20}\ \mathrm{s}$ single-orientation; algebraic-depth-proxy diagnostic $7.32\times 10^{-20}\ \mathrm{s}$, or $3.66\times 10^{-20}\ \mathrm{s}$ single-orientation) and $|H_{\rm resid}| = 1.13\times 10^{-20}$ to $9.80\times 10^{-20}\ \mathrm{s}$ ($4.13\times 10^{-20}$ to $3.38\times 10^{-19}$ fractional) across the proposed 20,000 km MEO $1{,}000\text{–}3{,}000\ \mathrm{km}$ triangles (versus $|H_{\rm resid}| \le 3.39\times 10^{-18}$ to $2.99\times 10^{-17}\ \mathrm{s}$ under the undressed Cassini ceiling).

Paper 16 separately reports an artifact-separated, single-sightline phase-closure detection; it does not claim continuous nanosecond proper-time circulation, exact $\pi$ quantization, or multi-sightline replication, and its injection-calibrated transfer efficiency and independent replication remain open. Direction-reversed $\mathrm{CW} - \mathrm{CCW}$ MEO triangle holonomy tests at $10^{-18}\text{–}10^{-20}$ fractional precision directly probe this canonical kinetically dressed regime alongside interplanetary closed-loop timing, altitude-varying optical clock networks, and matter-wave interferometry.

Keywords: general relativity, experimental tests, underdetermination, synchronization, GPS, gravitational redshift, Shapiro delay, multi-messenger astronomy

## 1. Introduction: The Experimental Canon

General relativity stands as one of the most precisely tested theories in physics. From the gravitational redshift measurements of Pound and Rebka (1960) to the multi-messenger observations of GW170817 (2017), a century of experiments has confirmed GR's predictions with high precision. Modern optical lattice clocks achieve fractional frequency comparisons at the $10^{-18}$ level and below, detecting gravitational time dilation across millimeter height differences. The Cassini spacecraft measured the Shapiro delay to constrain the PPN parameter γ to within $2 \times 10^{-5}$ of unity. The Global Positioning System, which incorporates relativistic corrections as a matter of routine engineering, is often cited as the most practical demonstration that "GR works."

Because these experiments achieve extraordinary precision across diverse regimes, their combined bounds tightly restrict deviations within standard single-metric post-Newtonian and local-Lorentz-invariance parameterizations. A central methodological question, however, is which specific geometric sectors and observable classes are constrained by this canon, and which remain underdetermined by existing measurement geometries.

This paper conducts a systematic methodological investigation of what the canonical precision tests of general relativity actually measure and constrain. The analysis shows that the canonical tests share structural features—most notably two-way signal paths, local single-frame comparisons, and high-density screened environments—that leave specific two-metric and non-exact clock-transport observables, exemplified here by the Temporal Equivalence Principle (TEP), largely untested by current configurations.

### 1.1 The Textbook Narrative

The experimental confirmation of GR is typically presented as a progression of increasingly precise tests:

| Experiment | Year | Claimed Precision | Result |
|---|---|---|---|
| Pound-Rebka (redshift) | 1960 | 1% | Confirms GR |
| Hafele-Keating (time dilation) | 1972 | 10% | Confirms GR |
| Gravity Probe A | 1976 | 7 × 10⁻⁵ | Confirms GR |
| GPS (operational) | 1978– | Meter-level positioning | Confirms GR |
| Cassini (Shapiro delay) | 2003 | 2 × 10⁻⁵ | γ = 1 |
| Gravity Probe B | 2011 | 0.3% | Confirms frame-dragging |
| LIGO/Virgo (GW detection) | 2015– | — | GWs exist |
| GW170817 (multi-messenger) | 2017 | few × 10⁻¹⁵ (under standard emission-time assumptions) | $c_\gamma = c_g$ |
| Optical clocks (JILA) | 2022 | 10⁻¹⁸ | Confirms redshift |

Each entry represents a genuine experimental achievement. The question is not whether these experiments were performed correctly, but what they actually test.

### 1.2 The Central Question

This paper asks: What do precision tests of relativity actually constrain?

The analysis identifies six structural limitations shared by the experimental canon:

- *Two-Way Measurement Dominance:* Nearly all tests use round-trip or reciprocity-even measurements, which cancel reciprocity-odd (direction-reversing) residuals. They remain sensitive to reciprocity-even anisotropy of the form $D(\hat n\cdot\nabla\phi)^2$ (Appendix B of Paper 0; §7.6 below).

- *Local/Global Conflation:* Tests of local Lorentz invariance are extrapolated to claims about global spacetime structure.

- *Model-Dependent Calibration:* Systems like GPS use GR-derived corrections to validate GR— demonstrating self-consistency within the framework, not independent confirmation.

- *Single-Path Multi-Messenger Limitations:* GW170817-type observations primarily constrain differential photon–graviton propagation and hence disformal cone tilt. They do not directly constrain common-mode conformal clock-rate structure along a shared path, although conformal scalar sectors remain indirectly constrained by PPN, equivalence-principle, and clock-comparison tests.

- *Theory-Laden Data Reduction:* Systematic corrections assume the framework being tested, making independent falsification practically difficult within standard pipelines.

- *The Proximity-Regime Screening Blind Spot:* Tests performed in deep potential wells (Earth's surface, solar system) probe only the screened regime where scalar-field gradients are continuously suppressed, leaving the active-shear dilute regime unexplored.

These limitations do not invalidate the experiments. They indicate that, in many cases, the tests primarily constrain parameter space within an assumed framework rather than systematically discriminating between alternatives.

The analysis throughout assumes a regime where disformal cone tilts are already constrained by multi-messenger bounds, and focuses on clock-sector structure that remains unconstrained within those limits.

#### Scope of Claim

This manuscript does not dispute the validity of canonical precision tests within their modeled domains. It argues that many flagship tests primarily constrain reciprocity-even observables, or even-parity two-way sums. They do not measure odd-parity synchronization holonomy $H_{\rm resid}$. Discrimination requires observables that are offset-invariant yet one-way and direction-reversing, or that probe spatial clock-correlation structure.

### 1.3 The Temporal Equivalence Principle: Theory Definition

The Temporal Equivalence Principle (TEP) is defined formally by a single manifold endowed with two metrics and a universal matter coupling. It is not an ad hoc modification but a systematic framework for dynamical time.

#### Formal Definition

Sector map: The conformal-reciprocal factors $(A_{\rm loc}, A_{\rm sp})$ govern clock rates, spatial correlation structure, reciprocal optical lensing, and a zero-free-parameter kinematic-reciprocal holonomy floor along $U_\mu$ at $B_{\rm eff}=0$ (driven by Earth's CMB-dipole velocity across Earth's screened radial gradient; Paper 0, §6), while the derivative-disformal factor $B(\phi)$ governs differential light-cone tilts and solar-gradient-locked residual holonomy. GW170817 primarily constrains photon–graviton differential propagation and hence derivative-disformal cone tilt. It does not directly constrain common-mode conformal clock-rate structure or shared-cone reciprocal optics ($c_{\rm GW}\equiv c_\gamma$) along a shared path, although conformal scalar sectors remain indirectly constrained by PPN, equivalence-principle, source-screening, and clock-comparison tests.

Screening and PPN compatibility: Rather than invoking discrete thin-shell boundaries, screening operates via the continuous spatial profile of the scalar time field, termed Temporal Topology. The locally active gradient sector, Temporal Shear, is suppressed in screened regimes by environmental state and boundary conditions, ensuring short-range Temporal Shear suppression while leaving the field light cosmologically. Near massive bodies, suppression of Temporal Shear suppresses the active-gradient/source-charge response $S_\Sigma$; the conformal amplitude/clock response $S_A$ is a distinct projection of the same environmental state, cleanly preserving PPN bounds without rigid boundary approximations.

1. The Action: For comparison, the canonical scalar baseline is defined in the Einstein frame ($g_{\mu\nu}$) by the action below; the operative screening realization replaces the scalar sector by the two-branch chronometric completion $\Lambda_T^4\mathcal{P}(\xi) - V(\phi) = -V(\phi)+\frac{2k}{3\Lambda_T^2}X|X|^{1/2}+X|X|/\Lambda_T^4$ with derived cosmic-drift scale $\Lambda_T = \sqrt{M_{\rm Pl}H_{\rm drift}/c} = 1.91\text{ meV}$ and $k\simeq16.03$, which carries no canonical unit small-$|X|$ term (Paper 0, §2.2):

$$S = \int d^4x \sqrt{-g} \left[ \frac{M_{\rm Pl}^2}{2} R - \frac{1}{2}
(\partial\phi)^2 - V(\phi) \right] + S_{matter}[\psi,
\tilde{g}_{\mu\nu}]$$

2. The Metrics: Gravity is governed by $g_{\mu\nu}$. All matter fields $\psi$ and clocks couple universally to the *matter metric* $\tilde{g}_{\mu\nu}$, written in isotropic conformal–disformal shorthand as (see Paper 0, §2.2 for the canonical $\sigma = 1$ Causal Area Reciprocity $(A_{\rm loc}, A_{\rm sp})$ decomposition along the chronometric temporal flow $U_\mu$):

$$\tilde{g}_{\mu\nu} = A^2(\phi) g_{\mu\nu} + B(\phi) \nabla_\mu\phi
\nabla_\nu\phi$$

3. The Coupling:

- Clocks: Ideal clocks measure proper time $\tau$ defined by $d\tau^2 = -\tilde{g}_{\mu\nu} dx^\mu dx^\nu$.

- Light: Photons propagate on null geodesics of $\tilde{g}_{\mu\nu}$. (In the isotropic-conformal subclass $B=0$ with $A_{\rm loc}=A_{\rm sp}$, these coincide with $g_{\mu\nu}$ null geodesics; in the resolved metric at $B=0$ they follow the shared temporal-lapse cone with coordinate speed $c_{\rm eff}=c\,N_{\rm GR}A_{\rm loc}^2/A_{\rm sp}$ on the canonical $\sigma=1$ branch.)

- Test Particles: Massive bodies follow geodesics of $\tilde{g}_{\mu\nu}$.

The key distinguishing predictions are therefore not local redshift or two-way light-time relations (where TEP can agree with GR), but global and statistical observables that probe synchronization integrability and spatial structure:

- Local physics is identical to GR in freely falling laboratories (EEP; locally invariant c).

- Clock residuals can exhibit spatially structured correlations (e.g., exponential decay with distance) if the scalar field has a finite correlation length.

- A convention-independent residual synchronization holonomy $H_{\rm resid}$ can be defined for direction-reversing, one-way closed loops after subtracting modeled GR loop effects.

- Light and gravitational-wave propagation remain consistent with existing constraints: shared-cone Causal Area Reciprocity ($F_{\rm TT}=A_{\rm loc}^2/A_{\rm sp}$) aligns photon and graviton cones ($c_{\rm GW}=c_\gamma$) while enforcing linear $\gamma_{\rm PPN}=1$ in the screened Solar System, and any disformal cone tilt is bounded below the $10^{-15}$ level.

- In high-acceleration environments (enclosed $M/r^2 \gtrsim g_t/G$), the suppression of Temporal Shear (vanishing incremental field gradient) reduces the effective scalar coupling, preserving PPN bounds through continuous geometric screening rather than discrete boundary cutoffs.

The existing experimental canon strongly constrains local Lorentz violation, PPN departures in the gravitational/light-propagation sector, and disformal cone tilts. In TEP, PPN compatibility is maintained through the continuous suppression of Temporal Shear where the ambient time-gradient is steep (weak-field: high-acceleration environments) rather than discrete boundary approximations. The experimental canon does not yet directly probe spatial clock-correlation structure or residual holonomy in genuinely one-way, direction-reversing closed loops.

#### Candidate Discriminators and Current Status

To ensure falsifiability, TEP specifies candidate observables where it can differ from GR. Where numerical values are quoted from the TEP research program, they are treated as reported results requiring independent replication.

| Observable | GR Prediction | TEP Prediction | Status |
|---|---|---|---|
| Distance-structured clock correlations | None (or systematic origin) | λ = 1,000–10,000 km | Suggested in exploratory GNSS analyses (order $10^3\text{–}10^4$ km scale) within the TEP program; requires independent, blinded replication using raw data |
| Orbital velocity coupling | No correlation | \|r\| > 0.5 with Earth's orbital velocity | Suggested in exploratory GNSS analyses within the TEP program; requires independent, blinded replication |
| Preferred-direction recovery | No preferred direction | annual-phase direction near Earth's aphelion velocity tangent; CMB apex anti-phase | Suggested in exploratory GNSS analyses within the TEP program; requires independent, blinded replication |
| Residual holonomy $H_{\rm resid}$ | 0 | 0 in the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or comoving with $U_\mu$; on canonical $\sigma = 1$ even at $B_{\rm eff} = 0$, a zero-parameter sidereal kinematic-reciprocal floor ($\vert H_{\rm resid}\vert  = 3.83 \times 10^{-21}$ s reference; $5.08 \times 10^{-21}\text{–}1.51 \times 10^{-20}$ s across 1,000–3,000 km equilateral MEO loops, reaching $3.17 \times 10^{-20}$ s at the $60^\circ$-inclined upper MEO geometry), plus $1.13 \times 10^{-20}\text{–}9.80 \times 10^{-20}$ s solar-diurnal disformal signal at $Z$-dressed $B_0 = +1$. *Note: GW170817 constrains the realized differential cone deformation, schematically $D\vert \nabla\phi\vert ^2 = (B/A^2)\vert \nabla\phi\vert ^2$, along the observed astrophysical propagation path.* | Untested (requires one-way closed loops) |
| Multi-constellation consistency | N/A | CV < 30% across GPS/GLONASS/Galileo/BeiDou | Untested (requires raw data analysis) |
| Proximity-regime screening transition | None (no regime change predicted) | Continuous active-to-screened recovery governed by $\mathcal S_\Sigma(\mathcal E)$, with $\rho_T$ as one macroscopic saturation/proximity proxy | Altitude-varying optical clock network, wide-binary systems |

Critical note: The first three observables target conformal-sector structure associated with A(φ), while the holonomy test targets both the canonical $\sigma = 1$ kinematic-reciprocal sidereal floor at $B_{\rm eff} = 0$ and the orthogonal solar-diurnal disformal channel at $B_{\rm eff} \neq 0$. The core argument of this paper concerns measurement geometry and does not assume that any specific GNSS-reported numerical value is correct.

### 1.4 Structure of This Paper

Section 2 develops the methodological framework for analyzing precision tests, introducing key distinctions between gauge-invariant and convention-dependent observables, two-way and one-way measurements, and local and global tests.

Sections 3–7 examine the major categories of precision tests:

- Section 3: Gravitational redshift tests (Pound-Rebka, optical clocks)

- Section 4: Time dilation tests (Hafele-Keating, GPS)

- Section 5: Light propagation tests (Shapiro delay, VLBI)

- Section 6: Multi-messenger constraints (GW170817)

- Section 7: Resonator tests (Michelson-Morley, cavity experiments)

Section 8 proposes experiments that could genuinely discriminate between GR and TEP: triangle holonomy tests, interplanetary closed-loop timing, and GNSS correlation replication.

Section 9 discusses the philosophical implications, situating the findings within the broader context of underdetermination in physics. Section 10 concludes.

### 1.5 Related Work

This analysis builds upon and extends several distinct strands of literature in gravitational physics, metrology, and the philosophy of science.

Test Theories of Relativity: Frameworks for testing Lorentz invariance, such as the Mansouri-Sexl (1977) formalism and the Standard Model Extension (SME) (Colladay & Kostelecký 1998), have long parameterized deviations from relativity. These frameworks primarily focus on local Lorentz violation (anisotropy, boost dependence) in single-metric contexts. TEP differs by accepting exact local Lorentz invariance (consistent with the tightest SME bounds) while allowing a GR-subtracted non-exact synchronization structure in the matter geometry.

Relativistic Metrology: The distinction between one-way and two-way time transfer is foundational in metrology (Ashby 2003). While two-way satellite time and frequency transfer (TWSTFT) and GPS Common-View are standard techniques for clock comparison, they are explicitly designed to cancel path delays. Recent proposals for "relativistic geodesy" with optical clocks (Mehlstäubler et al. 2018) focus on measuring the geopotential $W$, assuming GR. This work explores the inverse problem: using clocks to test the framework that defines $W$.

Philosophy of Simultaneity: The conventionality of simultaneity (Reichenbach 1928; Grünbaum 1973; Salmon 1977) establishes that one-way light speed is a convention in special relativity. Malament (1977) establishes synchronization uniqueness relative to a specified causal structure. TEP does not introduce separate clock and photon causal structures; instead it asks whether the universal matter-metric synchronization connection contains a GR-subtracted non-exact component measurable through closed-loop holonomy.

Theory-Laden Experimentation: The challenge of "epistemological circularity" in precision tests—where data reduction relies on the theory being tested—has been discussed by Franklin (1986) and others. This analysis extends that discussion to modern precision cosmology and GNSS data processing, identifying specific pipelines (e.g., common-mode filtering) that enforce theoretical priors.

To forestall misunderstanding, this paper does not claim:

- That GR is wrong

- That precision tests are flawed or incompetent

- That TEP is correct

- That all alternatives to GR are viable

The claim is narrower and more specific: the existing experimental canon does not directly probe the observables that distinguish GR from TEP. This underdetermination is resolvable through new experimental configurations that have not yet been performed.

## 2. Methodological Framework

Before examining individual experiments, it is essential to establish the conceptual tools required to distinguish what precision tests actually measure from what they are commonly claimed to measure. This section develops five key distinctions that structure the subsequent analysis.

Screening in TEP is represented at the theory level by the environmental operator $S_\Sigma(\mathcal{E})$. Quantities such as $\rho_T$, $R_T(M)$, $S_\oplus(r)$, compactness $\Phi/c^2$, local stellar density, geometric coherence length, and channel-specific response coefficients are domain-specific projections of $\mathcal{E}$, not independent screening mechanisms and not interchangeable universal thresholds. Each is an observational transfer model that parameterizes the same underlying operator in a regime-appropriate form.

### 2.1 Gauge-Invariant vs. Convention-Dependent Observables

Not all physical quantities carry the same epistemological weight. A fundamental distinction exists between gauge-invariant observables—quantities that remain unchanged under coordinate transformations—and convention-dependent quantities that depend on arbitrary choices.

#### Definition 2.1: Gauge-Invariant Observable

An observable O is gauge-invariant if and only if its value is independent of the coordinate system, synchronization convention, or reference frame used to compute it.

Examples of gauge-invariant observables include:

- Proper time elapsed along a worldline: τ = ∫ ds

- Round-trip light travel time between two events

- Frequency ratio of co-located clocks

- Interference fringe count in closed optical paths

Examples of convention-dependent quantities include:

- One-way speed of light (depends on synchronization)

- Coordinate time difference between spatially separated events

- Simultaneity of distant events

Most precision tests measure gauge-invariant quantities that are highly sensitive to the conventional gravitational sectors. Gauge invariance itself does not exclude sensitivity to TEP—in particular, the GR-subtracted closed-loop residual holonomy $H_{\rm resid}(C) = \oint_C (\tilde{\sigma} - \sigma_{\rm GR})$ is itself strictly gauge-invariant (Paper 0, Appendix A3).

The proposed underdetermination arises instead because the existing measurement configurations (predominantly two-way, single-path, or local co-located comparisons) do not generally isolate the particular GR-subtracted, non-exact transport and spatial-correlation observables targeted here, accessing only the subset of gauge-invariant observables on which GR and TEP explicitly agree.

### 2.2 Two-Way vs. One-Way Measurements

The distinction between two-way (round-trip) and one-way measurements is not merely technical but fundamental to what can be tested.

#### The Reichenbach Synchronization Problem

The one-way speed of light cannot be measured without first establishing a synchronization convention between spatially separated clocks. But any synchronization convention presupposes a one-way speed of light. This circularity means the one-way speed is convention-dependent, not empirically determinable.

Two-way measurements avoid this circularity by using a single clock:

$$t_{\text{round-trip}} = t_{\text{return}} - t_{\text{emit}} \quad
\text{(single clock, gauge-invariant)}$$

However, this gauge-invariance comes at a cost: two-way measurements cancel reciprocity-odd (direction-reversing) residuals, though they remain sensitive to reciprocity-even anisotropy of the form $D(\hat n\cdot\nabla\phi)^2$ (Appendix B of Paper 0; §7.6 below). If light travels at c + v in one direction and c − v in the return direction, the round-trip time is:

$$t_{RT} = \frac{L}{c+v} + \frac{L}{c-v} = \frac{2Lc}{c^2 - v^2} \approx
\frac{2L}{c} + O\left(\frac{v^2}{c^2}\right)$$

The first-order direction-dependent term cancels exactly. This is not a limitation of experimental precision but a mathematical necessity: round-trip measurements are reciprocity-even and cannot probe reciprocity-odd effects.

### 2.3 Local vs. Global Tests

A third crucial distinction separates local tests—performed within a single freely falling frame—from global tests that probe the structure of spacetime across extended regions.

#### The Equivalence Principle Hierarchy

- *Weak Equivalence Principle (WEP):* All bodies fall with the same acceleration in a gravitational field.

- *Einstein Equivalence Principle (EEP):* In local freely falling frames, non-gravitational physics is Lorentz-invariant.

- *Strong Equivalence Principle (SEP):* EEP extends to gravitational physics; local gravitational experiments are position-independent.

In TEP, local matter-frame Lorentz invariance and universality of free fall follow directly from universal coupling to the single causal metric $\tilde{g}_{\mu\nu}$ in every freely falling frame, while environmental screening ($S_\Sigma(\mathcal{E}) \to 0$, $B(\phi)(\nabla\phi)^2 \to 0$) governs whether finite-baseline gradients or disformal responses are observable across a given experimental region. When the measurement region is small compared to the scalar field's correlation scale and the observable shear and disformal sectors are suppressed, non-gravitational physics reduces to special relativity with invariant $c$. Within that fully screened, sufficiently local regime and for single-metric-reducible observable classes, point-like local tests—however precise—reduce to the same tangent-space limit as GR. Distinguishing the two frameworks requires either unscreened gradient/boundary observables or non-local and statistical observables: spatial covariance in clock residuals across extended baselines and a GR-subtracted residual holonomy $H_{\rm resid}$ defined by genuinely one-way, direction-reversing closed loops.

The operational criterion for "local" is whether the measurement region is small compared to the curvature scale. Modern optical clock experiments operate at millimeter scales where spacetime curvature is negligible—they are quintessentially local tests.

### 2.4 The Screening Blind Spot: Temporal Topology and Proximity Regimes

A fourth distinction concerns the density environment in which experiments are performed. The canonical precision tests are overwhelmingly conducted in dense gravitational environments: Earth's surface, the solar system, or laboratory frames embedded in screened-source or locally constrained regimes. In scalar-tensor frameworks with environment-dependent screening, these locations correspond to regimes where the scalar field gradient is strongly suppressed.

#### Temporal Topology and Temporal Shear

In TEP, screening is formulated as a continuous geometric effect rather than a discrete thin-shell boundary. Temporal Topology is the continuous spatial profile of $\ln A(\phi)$. A density-dependent $V_{\rm eff}(\phi;\rho)$ is one optional local realization, not the defining screening law (Paper 0, Axiom A4). In high-acceleration environments (enclosed $M/r^2 \gtrsim g_t/G$), the ambient field's kinetic stiffness suppresses the incremental field gradient (Temporal Shear, ∇φ), driving the shear response toward zero while the Temporal Topology persists. This continuous suppression reconciles local null tests with cosmological dynamics without invoking step-function boundary conditions.

The operative quantity for Temporal Shear coupling and clock-sector effects is the local field gradient (Temporal Shear). In high-acceleration environments (enclosed $M/r^2 \gtrsim g_t/G$), suppression of Temporal Shear by environmental state and boundary conditions suppresses the active-gradient/source-charge response $S_\Sigma$; the conformal amplitude/clock response $S_A$ is a distinct projection of the same environmental state, cleanly preserving PPN bounds. In dilute regions, the gradient recovers and the field becomes cosmologically active.

$$\Sigma_\mu^{\text{obs}} = \mathcal{S}_\Sigma(\mathcal{E}) \, \nabla_\mu \ln A(\phi),$$

where the environmental state is

$$\begin{aligned}
\mathcal{E} = \{&\rho, \Phi/c^2, \nabla\rho, \nabla\Phi, \text{compactness}, R_T(M), \\
&\text{proximity}, T, z, \text{boundary geometry}, \text{coherence volume}\}.
\end{aligned}$$

This single operator unifies density-saturation, compactness, proximity, thermodynamic/environmental-state response, lensing/cosmological covariance screening, and wide-binary environmental screening across the entire TEP corpus.

The experimental consequence is that existing precision tests probe the deeply screened regime, where Temporal Shear vanishes continuously. They are insensitive to the field's behavior in the active-shear dilute regime where large-scale structural effects originate. This creates an observable underdetermination in the tested proximity-regime configuration: experiments constrain the screened limit while leaving the active-shear limit largely unexplored.

Discriminating tests must therefore either probe dilute environments where Temporal Shear recovers (wide binary systems, galactic halos), map the continuous transition using altitude-varying clock networks, or detect spatial correlations on scales where the field gradient remains active.

### 2.5 Single-Path vs. Multipath Configurations

The final distinction concerns whether signals traverse a single path or multiple paths through spacetime.

#### Common-Mode Cancellation

When two signals traverse the same path, any path-dependent effects cancel in their comparison. This is why GW170817—where photons and gravitons traveled the same ~130 million light-year path—constrains only their differential propagation speed, not their common-mode time dilation.

TEP phenomenology arises from:

- Multipath configurations (gravitational lensing, where rays sample different field values)

- Statistical correlations (GNSS, where spatial structure ⟨φ(x)φ(x')⟩ is probed)

- Closed loops with direction reversal (residual holonomy $H_{\rm resid}$ after subtracting modeled GR loop effects)

Single-path, single-direction measurements—the dominant mode of precision tests—are structurally incapable of detecting these signatures.

### 2.6 Summary: The Measurement Taxonomy

| Measurement Type | Gauge Status | Sensitive To | Blind To |
|---|---|---|---|
| Two-way, local | Invariant | Local Lorentz violation | Direction-dependence, global structure |
| Two-way, global | Invariant | PPN parameters (γ, β) | Odd-parity effects, synchronization |
| One-way, single-path | Convention-dependent | Relative clock rates | Absolute synchronization |
| One-way, closed-loop | Invariant | Residual holonomy $H_{\rm resid}$, path-dependence | — |
| Screened (high-acceleration environment) | Invariant | Screened PPN limits | Unscreened dilute behavior |

The 'proximity-regime' boundaries defined by deep local potential wells are physical manifestations of the abstract environmental operator $\mathcal{S}_\Sigma(\mathcal{E})$. Because standard precision tests overwhelmingly operate within deeply saturated macro-environments, they effectively probe only the screened limit of the continuous screening curve, fundamentally blinding these experimental protocols to the active temporal shear. Following Paper 0, $S_A$ is the amplitude/clock projection and $S_\Sigma$ is the active-gradient/source-charge projection. They are distinct responses of the same environmental state $\mathcal{E}$.

The final row—one-way closed-loop measurements—represents the only configuration capable of testing synchronization integrability. No high-precision relativistic-gravity test has directly targeted a convention-independent, direction-reversing, one-way loop observable designed to detect non-integrable synchronization beyond modeled GR terms. Nor has any precision test directly probed the active-shear dilute regime where Temporal Shear recovers and scalar-field spatial structure becomes detectable.

### 2.7 Canonical Tests and Their Constrained Sectors

The following table summarizes which theoretical sectors the canonical precision tests actually constrain. Understanding these mappings clarifies why TEP's clock-response sector ($\kappa_X$) and residual holonomy ($H_{\rm resid}$) remain largely untested.

| Test | Sector Constrained |
|---|---|
| Cassini (Shapiro delay) | $\Sigma_\mu^{\rm obs}$, source charge, Shapiro sector |
| MICROSCOPE (Eötvös) | Composition-dependent scalar charge |
| GW170817/GRB170817A | Disformal cone tilt (differential photon-graviton speed) |
| GNSS/RINEX/SLR | Covariance sector (two-way clock comparisons) |
| Cepheids/pulsars/JWST | $\kappa_X$ clock-response sector (astronomical distance-ladder) |
| Triangle holonomy | $H_{\rm resid}$ (residual synchronization holonomy) |

The pattern is clear: existing tests constrain source-coupling, composition, and light-propagation sectors, but do not directly probe the clock-response coefficients $\kappa_X$ or the residual holonomy $H_{\rm resid}$ that discriminate TEP from GR. These coefficients nonetheless occupy a shared phenomenological regime across independent channels: the Cepheid ladder-level response is measured at $\kappa_{\rm Cep}$ = (0.665–1.275) × $10^{6}$ mag in Paper 11 (multi-block joint to redshift-only estimators), bracketing the prespecified channel benchmark $\kappa_{\rm gal} = (9.6 \pm 4.0) \times 10^5$ mag — grounded in the Cepheid envelope density ratio $\rho_T/\langle\rho\rangle(10\text{ d}) = 8.45 \times 10^5$, where the SH0ES period-quadratic carrier fit constrains the amplitude-sector product $\lambda_0 \rho_T$ = 0.233 ± 0.086 g cm⁻³ (six-model median; 0.226 ± 0.084 g cm⁻³ standalone screened, λ₀ = 0.0113 ± 0.0042 at $\rho_T$ = 20 g cm⁻³; baseline unscreened fit 0.199 ± 0.080 g cm⁻³; Paper 11, Steps 62, 63, and 67) — while the millisecond-pulsar channel's analogous full response coefficient is $\tilde{\kappa}_{\rm MSP} = (3.9 \pm 2.2) \times 10^4$, drawn from an unsuppressed geometric scale of $\sim 10^6$ (Paper 10). None of these figures is directly comparable to Cassini's γ constraint or MICROSCOPE's composition bounds.

## 3. The Gravitational Redshift Tests

Gravitational redshift experiments—from Pound-Rebka (1960) to modern optical lattice clocks—are often cited as the most precise confirmations of general relativity. This section examines what these experiments test and why they do not directly probe the observables that distinguish GR from TEP.

### 3.1 The Canonical Experiments

##### 3.1.1 Pound-Rebka-Snider (1960–1965)

The Pound-Rebka experiment measured the gravitational redshift of 14.4 keV gamma rays traveling 22.5 meters vertically in the Jefferson Tower at Harvard. The observed fractional frequency shift:

$$\frac{\Delta\nu}{\nu} = \frac{gh}{c^2} = \frac{(9.8 \text{ m/s}^2)(22.5 \text{ m})}{(3 \times 10^8 \text{ m/s})^2} \approx 2.5 \times 10^{-15}$$

agreed with the GR prediction to within 1% (later improved to 0.1% by Pound and Snider).

**Critical Analysis:**

#### Methodological Analysis

The experiment compares the frequency of gamma rays emitted at height h₁ with those absorbed at height h₂. Both emission and absorption occur locally—the comparison is between two local measurements connected by light propagation.

TEP predicts identical local physics in freely falling frames. The gravitational redshift arises from the difference in gravitational potential between emission and absorption points—a prediction shared by any metric theory satisfying EEP.

##### 3.1.2 Gravity Probe A (1976)

Gravity Probe A flew a hydrogen maser to 10,000 km altitude, comparing its frequency with ground-based masers. The experiment confirmed gravitational time dilation to 7 × 10⁻⁵ relative precision.

**Critical Analysis:**

#### Methodological Analysis

The comparison used two-way microwave links: signals were sent up to the spacecraft and transponded back. The round-trip nature of the measurement makes it insensitive to any direction-dependent propagation effects.

The experiment confirms that clocks at different gravitational potentials run at different rates—a prediction common to GR, TEP, and all metric theories of gravity.

##### 3.1.3 Modern Optical Lattice Clocks (2010–present)

Jun Ye's group at JILA has achieved gravitational redshift measurements at the $10^{-18}$ level and below, detecting time dilation across millimeter height differences. These represent the most precise measurements of gravitational effects ever performed.

"We greatly benefit from rejection of common-mode systematic shifts thanks to 
ensembles sharing the same optical lattice."
— Bothwell et al. (2022)

**Critical Analysis:**

#### Methodological Analysis

The quoted statement reveals the experimental configuration: clock ensembles share the same optical lattice, enabling common-mode rejection. This is a local comparison within a single laboratory frame.

The measurement scale (millimeters) is vastly smaller than any curvature scale. These are quintessentially local tests of the equivalence principle, not probes of global spacetime structure.

Optical clock metrology also includes long-baseline comparisons (for example via phase-stabilized optical fiber links) used for relativistic geodesy and time-scale realization. These experiments must be carefully distinguished from closed-loop holonomy tests. Active two-way Doppler noise cancellation suppresses first-order propagation-path noise and reciprocity-odd link perturbations, but it does *not* cancel endpoint proper-frequency differences between spatially separated clocks: the exact-one-form identity $\oint_C d\ln A = 0$ applies strictly to synchronization transport around a closed loop returning to its starting point, whereas an open-path frequency comparison between remote laboratories retains endpoint conformal rate ratios $\nu_2/\nu_1 = A(\phi_2)/A(\phi_1)$ just as relativistic geodesy retains gravitational potential differences (Paper 0, §2.2–2.3).

Open-path continental fiber links therefore probe the conformal clock-rate amplitude and spatial-covariance sector directly, while remaining structurally blind to closed-loop synchronization holonomy unless the topology closes ($b_1 \ge 1$) with directional links. In the 65-day European optical-fiber campaign connecting seven optical clocks across NPL, LNE-SYRTE, PTB, and INRIM over 785–2,393 km fiber links (Pizzocaro et al. 2026, *Phys. Rev. Research* 8, 033250; dataset `10.5281/zenodo.16539534`), the homonuclear $^{171}\mathrm{Yb}^+$ E3 comparison across the 2,155 km NPL–PTB fiber link (705 km baseline) sets a static differential frequency-offset consistency bound of $(-7.1 \pm 7.7) \times 10^{-18}$ ($1\sigma$; conditional $95\%$ single-effect envelope $\le 2.2 \times 10^{-17}$, with $1$ s 3-node star-tree closure at $-4.39\times 10^{-20}$ on the $b_1 = 0$ tree). Concurrently, multi-atom optical lattice comparisons unmask a $\tau_{\rm DL} = 8.68\text{–}27.92 \times 10^{-18}$ sub-mHz between-day excess floor across the 705–915 km remote baselines versus $0.00 \times 10^{-18}$ co-located at NPL ($7.86\times 10^{-18}$ and $24.76\times 10^{-18}$ locally at PTB), isolating a four-clock common-epoch remote baseline excess $\sigma_{\rm baseline}(705\text{ km}) = 7.63\text{–}7.74 \times 10^{-18}$ on $212{,}605$ simultaneous $1$ s epochs—overlapping the Paper-1-motivated $100$ ks comparison band ($2.1\text{–}12.0 \times 10^{-18}$) with an eight-pair distance ordering of Spearman $\rho = +0.927$ (nominal $p = 9.4\times 10^{-4}$; grouped and leave-one-clock controls remain weaker, so clock-specific and environmental systematics must be excluded by pre-registered replication; Paper 33, Step 181).

TEP Axiom 2 states: "In local freely falling frames, physics reduces exactly to special relativity with invariant c." These experiments confirm this axiom—they cannot test whether synchronization is globally integrable.

### 3.2 What Redshift Tests Measure

Gravitational redshift and frequency-comparison experiments divide into three distinct observable classes: (i) local vertical redshift ratios within a single potential gradient, (ii) open-path long-baseline clock-frequency ratios across spatially separated laboratories, and (iii) closed-loop synchronization holonomy around non-trivial circuits ($b_1 \ge 1$). Local redshift experiments measure the ratio of proper times between two heights in a common gravitational potential:

$$\frac{d\tau_1}{d\tau_2} = \sqrt{\frac{\tilde{g}_{00}(x_1)}{\tilde{g}_{00}(x_2)}} \approx \frac{A(\phi_1)}{A(\phi_2)}\left(1 + \frac{\Phi_1 - \Phi_2}{c^2}\right)$$

The conformal factor in this ratio is not an independent clock anomaly, because test bodies and clocks share the same lapse. In the static weak-field limit writing the matter-frame lapse $\tilde N\equiv\sqrt{-\tilde g_{00}}$, the free-fall acceleration is $\mathbf a_{\rm test} = -c^{2}\nabla\ln\tilde N$ while the clock-rate ratio is $d\tau_1/d\tau_2 \simeq \tilde N(\mathbf x_1)/\tilde N(\mathbf x_2)$, so the redshift between any two points equals the line integral of the acceleration measured along any connecting path, identically. Position invariance is therefore exact in any universal-coupling metric theory, TEP included. What redshift experiments constrain is the relation between the true lapse and the Newtonian potential inferred under a general-relativistic mass model — the screened-shear sector $S_\Sigma$ — rather than local position invariance itself (Paper 0, §7).

Local redshift ratios confirm EEP and local Lorentz invariance, while open-path long-baseline frequency comparisons remain sensitive to conformal-sector environmental clock-rate differences and distance-structured spatial covariance ($A(\phi_1)/A(\phi_2)$). Neither class, however, measures:

- Closed-loop synchronization integrability ($\oint_C \tilde{\sigma}$)

- Path-dependence of clock transport around non-trivial loops ($b_1 \ge 1$)

- Non-exact disformal transport curvature ($B(\phi) \neq 0$)

### 3.3 The ACES Mission: A Missed Opportunity?

The Atomic Clock Ensemble in Space (ACES), scheduled for the International Space Station, will compare space-based and ground-based atomic clocks with unprecedented precision. The mission aims to test gravitational redshift at the $2\text{–}3 \times 10^{-6}$ level (Savalle et al. 2019).

**Critical Analysis:**

#### Configuration Analysis

ACES uses microwave and optical links for clock comparison. The microwave link (MWL) employs two-way time transfer—signals travel up and down, with the comparison derived from the round-trip.

While ACES will achieve high precision, its two-way configuration makes it structurally incapable of detecting synchronization holonomy. The experiment will confirm (or constrain) the gravitational redshift formula but cannot test whether synchronization is path-dependent.

### 3.4 Summary: Local Precision, Global Blindness

#### What Gravitational Redshift Tests Confirm

- Clocks at different gravitational potentials run at different rates

- The rate difference follows dτ/dt = √(1 + 2Φ/c²) to high precision

- Local Lorentz invariance has been tested to very high, sector-dependent precision (with optical-clock frequency comparisons reaching the $10^{-18}$ level)

- The Einstein Equivalence Principle is satisfied

#### What They Cannot Test

- Whether synchronization is globally integrable around closed loops ($b_1 \ge 1$)

- Whether clock transport around closed loops accumulates disformal holonomy

- Whether one-way light transport exhibits path-dependent synchronization curvature

- Closed-loop GR vs. TEP integrability predictions (whereas open-path long-baseline optical-clock comparisons remain sensitive to conformal-sector environmental rate structure and spatial covariance, as probed in Paper 33 Step 181)

The gravitational redshift tests are triumphs of experimental physics. They confirm that gravity affects time—an insight that transformed the understanding of the universe. These experiments were not designed to probe global synchronization structure, and it would be unreasonable to criticize them for not testing something outside their scope. The point is that theories agreeing on local physics (like GR and TEP) do not directly probe the specific loop and correlation observables that differ between them in the regime considered here.

The proposed loop and correlation experiments should therefore be seen as complementary additions to, not replacements for, the existing experimental canon.

## 4. The Time Dilation Tests

Time dilation experiments—from Hafele-Keating's circumnavigating clocks to GPS satellite corrections—are frequently cited as strong evidence that "time runs differently" in different reference frames. This section examines the logical structure of these claims.

### 4.1 The Hafele-Keating Experiment (1972)

In October 1971, Joseph Hafele and Richard Keating flew cesium atomic clocks on commercial aircraft around the world—eastward and westward—comparing them with reference clocks at the U.S. Naval Observatory. The observed time differences:

| Direction | Predicted (ns) | Observed (ns) |
|---|---|---|
| Eastward | −40 ± 23 | −59 ± 10 |
| Westward | +275 ± 21 | +273 ± 7 |

The results are celebrated as confirming both special relativistic time dilation (velocity-dependent) and general relativistic gravitational time dilation (altitude-dependent).

**Critical Analysis:**

#### Methodological Analysis

The experiment measures the proper time difference Δτ between clocks that separate and reunite. This is a gauge-invariant quantity—the "twin paradox" resolved by comparing clocks at the same spacetime point.

Crucially, the clocks return to their starting point. The measurement is of accumulated proper time around a closed loop, not of synchronization between spatially separated clocks.

In the isotropic-conformal shorthand ($\sigma = -1$, $\tilde g_{\mu\nu} = A^2 g_{\mu\nu}$ at $B = 0$) or in a frame comoving with the cosmic synchrony vector $U_\mu$ in a static field, the GR-subtracted closed-loop synchronization residual vanishes ($H_{\rm resid} = 0$); clock comparisons then differ from GR only through reciprocity-even lapse-rate factors, while on the canonical $\sigma = 1$ reciprocal metric a finite kinematic-reciprocal sidereal holonomy floor arises at $B_{\rm eff} = 0$ whenever the loop moves relative to $U_\mu$ (§8.2.3), alongside the solar-gradient-locked disformal contribution at $B_{\rm eff} \neq 0$. The Hafele-Keating result confirms that proper time depends on the worldline traversed—a prediction shared by GR, TEP, and all metric theories.

#### The Closed-Loop Limitation

When clocks reunite, their comparison is unambiguous. Yet this feature—the closure of the loop—eliminates sensitivity to synchronization holonomy. The experimentally relevant discriminator is a GR-subtracted residual holonomy $H_{\rm resid}$, defined by genuinely one-way, direction-reversing closed loops after subtracting modeled GR loop effects (Sagnac, Shapiro, gravito-magnetic terms). Closed-worldline proper-time comparisons do not access $H_{\rm resid}$.

Hafele-Keating confirms: "Different worldlines accumulate different proper times."

Hafele-Keating cannot test: "Is synchronization of distant clocks path-independent?"

### 4.2 Muon Lifetime Experiments

Cosmic ray muons, traveling at relativistic speeds, exhibit extended lifetimes compared to muons at rest. The observed lifetime dilation factor γ = 1/√(1 − v²/c²) agrees with special relativity to high precision.

**Critical Analysis:**

#### Methodological Analysis

Muon lifetime measurements compare the decay rate of moving muons (in the lab frame) with the known rest-frame lifetime. This is a comparison of proper times along different worldlines—the muon's worldline versus a hypothetical stationary worldline.

The measurement confirms time dilation as a function of velocity. It does not involve synchronization of spatially separated clocks and cannot probe synchronization structure.

### 4.3 The Galileo Eccentric Orbit Test (2018)

In 2014, two Galileo satellites (GSAT-0201 and GSAT-0202) were accidentally launched into highly eccentric orbits instead of circular ones. This "fortunate accident" enabled the most precise test of gravitational redshift since Gravity Probe A in 1976.

The eccentric orbits (perigee ~17,180 km, apogee ~26,020 km) produce a periodic modulation of the gravitational potential experienced by the onboard hydrogen masers. Delva et al. (2018) and Herrmann et al. (2018) independently analyzed 1008 days of data, measuring:

```

    α = (+0.19 ± 2.48) × 10⁻⁵

```

where α parameterizes deviations from the GR prediction (α = 0 in GR). This represents a factor 5.6 improvement over Gravity Probe A.

**Critical Analysis:**

#### Methodological Analysis

The Galileo test measures the periodic variation in clock frequency as the satellite moves between perigee and apogee. This is a comparison of the same clock at different gravitational potentials—a local measurement of how clock rate depends on potential.

The measurement uses two-way time transfer via GNSS signals. The satellite clock is compared with ground clocks through standard GNSS processing, which assumes GR-based corrections for signal propagation.

TEP predicts identical local clock rates to GR. The gravitational redshift formula dτ/dt = √(1 + 2Φ/c²) is shared by both theories. The Galileo test confirms this formula with unprecedented precision but cannot probe synchronization structure.

#### What the Galileo Test Cannot Probe

The test measures how a single clock's frequency varies with gravitational potential. It does not test whether synchronization between spatially separated clocks is path-independent. The periodic signal is entirely predicted by both GR and TEP.

### 4.4 Gravity Probe B (2011)

Gravity Probe B measured two predictions of general relativity: the geodetic effect (spacetime curvature caused by Earth's mass) and frame-dragging (spacetime being "dragged" by Earth's rotation). Four ultra-precise gyroscopes orbited Earth for 18 months, measuring their precession relative to a distant guide star.

The results confirmed GR predictions:

| Effect | GR Prediction | Measured | Precision |
|---|---|---|---|
| Geodetic precession | −6606.1 mas/yr | −6601.8 ± 18.3 mas/yr | 0.28% |
| Frame-dragging | −39.2 mas/yr | −37.2 ± 7.2 mas/yr | 19% |

**Critical Analysis:**

#### Methodological Analysis

Gravity Probe B measures gyroscope precession—the rotation of a spin axis relative to distant stars. This is a local measurement: the gyroscope and its reference telescope occupy the same spacecraft, comparing local inertial frames with the distant stellar reference.

The geodetic effect arises from spacetime curvature; frame-dragging from the rotation of the central mass. Both are predictions of how local inertial frames precess relative to infinity—not tests of synchronization structure.

TEP preserves local Lorentz invariance exactly. Gyroscope precession depends on the local connection coefficients (Christoffel symbols), which are identical in GR and TEP in the screened Solar-System limit. The experiment confirms that spacetime is curved as GR predicts; it cannot test whether synchronization is globally integrable.

#### The Local Frame Limitation

Gravity Probe B compares a local gyroscope with a distant reference direction. The comparison involves light from the guide star reaching the telescope—a single-path measurement that cannot probe synchronization holonomy.

To test TEP, one would need to compare gyroscopes at different locations and ask whether their precessions are consistent with a globally integrable synchronization. GP-B's single-satellite design cannot perform this test.

### 4.5 The GPS System: Model-Dependent Calibration

The Global Positioning System is frequently cited as the most practical demonstration of relativistic effects. GPS satellites carry atomic clocks that are pre-corrected for both special relativistic (velocity) and general relativistic (gravitational) time dilation. This section examines the logical structure of GPS as a test of GR.

##### 4.5.1 The Standard Narrative

GPS satellites orbit at ~20,200 km altitude with velocity ~3.9 km/s. The combined relativistic correction is approximately +45 μs/day (gravitational) minus 7 μs/day (velocity), yielding a net +38 μs/day correction applied to satellite clocks.

The argument proceeds: GPS works at meter-level accuracy; therefore, the relativistic corrections must be correct; therefore, GR is confirmed.

##### 4.5.2 Model-Dependent Calibration

**Critical Analysis:**

#### The Logical Structure: Sufficiency vs. Uniqueness

The engineering success of GPS is a powerful result, but its epistemological status requires precise characterization:

- Sufficiency: GPS demonstrates that the GR framework is *sufficient* to maintain synchronization at the nanosecond level. The corrections derived from GR work.

- Internal Consistency: The system validates the self-consistency of the GR model. When clocks are corrected according to GR, the navigation solutions close.

- Non-Uniqueness: This success does not mathematically prove that GR is the *only* theory capable of producing these results. Any theory that agrees with GR on local clock rates (the source of the corrections) and light propagation (for two-way/common-view transfer) would yield an identical engineering system.

Crucially, GNSS data *can* constrain deviations from GR, but only if analyzed with alternative models and, most importantly, with access to raw observables before standard relativistic corrections are baked into the data products.

#### Sufficiency vs. Necessity

GPS proves that GR is sufficient for navigation, but not that it is necessary.

Any theory that predicts the same local clock rates as GR would produce identical corrections and identical navigation performance. GPS cannot distinguish between theories that agree on local clock behavior but differ on global synchronization structure.

"These clocks read the coordinate time t... would be self-consistently
synchronized if one brought them together—assuming that general
relativity is correct."
— Ashby (2003), Living Reviews in Relativity

The phrase "assuming that general relativity is correct" is not a criticism of GPS engineering—it is a precise statement of the logical structure. GPS demonstrates that GR provides a self-consistent framework for navigation. It does not demonstrate that GR is the unique framework capable of doing so.

##### 4.5.3 What a TEP Signal Would Look Like in GPS Residuals

If TEP effects exist, they would appear in GPS data as specific systematic patterns. Understanding these signatures is essential for determining whether GPS could detect or has already filtered out such effects.

#### TEP Signatures in GPS Residuals

| TEP Effect | GPS Manifestation | Standard Interpretation | Distinguishing Feature |
|---|---|---|---|
| Distance-structured correlations | Correlated clock residuals between nearby stations | "Common-mode error" (filtered out) | Exponential decay with distance (~4000 km scale) |
| Residual holonomy $H_{\rm resid}$ | Systematic position bias in closed-loop solutions | "Network adjustment error" | Direction-dependent, not random |
| Scalar field gradient | Altitude-dependent clock drift beyond GR | "Satellite clock instability" | Correlated across satellites at similar altitudes |
| Temporal coherence | Day-to-day correlation in residuals | "Environmental systematic" | Persists after environmental correction |

##### 4.5.4 Reported Evidence from GNSS Analysis

Exploratory analysis of GNSS clock products from multiple analysis centers (CODE, IGS, ESA) within the TEP research program has suggested systematic patterns consistent with TEP predictions:

- Distance-structured correlations: Clock residuals reportedly show exponential decay with inter-station distance, with a characteristic scale of order $10^3\text{–}10^4$ km

- Cross-center consistency: The same pattern reportedly appears in independent processing pipelines (R² = 0.92–0.97 between centers)

- Temporal persistence: The correlation structure reportedly persists over 25 years of data (2000-2025)

- Ionospheric independence: The signal is reportedly invariant under geomagnetic storm stratification (Kp < 3 vs Kp ≥ 3)

These reported observations require independent verification. If confirmed, they would demonstrate that GPS/GNSS data contains systematic structure that standard processing treats as "error" rather than "signal." If refuted, they would constrain the TEP parameter space. Either outcome advances scientific understanding.

##### 4.5.5 The Filtering Problem

#### What GPS Processing Removes

Many high-precision GNSS processing pipelines can suppress spatially correlated residual structure through:

- Reference frame constraints: Network solutions are constrained to minimize global residuals

- Common-mode filtering: Correlated signals across stations are removed as "systematic errors" (see Dong et al. 2006)

- Clock modeling: Polynomial models absorb slow drifts (Kouba & Héroux 2001)

- Ambiguity resolution: Integer constraints enforce consistency

If TEP produces distance-structured clock correlations, standard processing would tend to suppress such structure as a systematic effect rather than preserve it as a candidate signal.

#### Concrete Example: How TEP Signals Are Filtered Out

Consider, hypothetically, two GNSS stations separated by ~3,000 km. Suppose a weak, distance-structured correlated component exists in the underlying observables after standard GR modeling.

What happens in standard GPS processing:

- Initial observation: Both stations show residual structure with partial coherence at the same epoch

- Network constraint: The processing software enforces that the global network residuals sum to zero (to maintain the reference frame)

- Common-mode removal: The correlated signal is identified as a "common-mode error" affecting multiple stations

- Filtering: The signal is removed by subtracting the network-wide mean or applying spatial filtering (e.g., PCA, Karhunen-Loève expansion; Dong et al. 2006)

- Final product: Clock residuals are decorrelated, and the TEP signature is suppressed to below detection threshold

Result: Any spatially coherent component can be classified as "systematic error" and partially removed. The extent of suppression is product- and analysis-center dependent.

This is why independent analysis of *raw* GNSS data (before common-mode filtering) is critical for testing TEP. Many standard GNSS products prioritize reference-frame stability and positioning performance, and are not designed to preserve subtle spatial-correlation structure for fundamental-physics inference.

##### 4.5.6 The TEP Perspective

TEP predicts identical local clock rates to GR. The frequency corrections applied to GPS satellites would be the same under TEP. The difference arises in synchronization structure—whether the coordinate time t is globally integrable.

GPS uses predominantly two-way time transfer and common-view methods for synchronization. These methods are insensitive to residual holonomy $H_{\rm resid}$. A nonzero $H_{\rm resid}$ beyond GR subtraction would manifest as systematic position errors with specific geometric signatures—but such signatures would be absorbed into the navigation solution as "common-mode errors" and filtered out.

**Validation:**

#### What Would Falsify GR via GPS?

For GPS to genuinely discriminate between GR and TEP, one would need to:

- Analyze raw clock residuals before common-mode filtering

- Test for distance-structured correlations (TEP predicts exponential decay)

- Perform closed-loop one-way timing tests (not two-way or common-view)

- Compare residual patterns with TEP and GR predictions

Exploratory analysis of GNSS clock products has suggested patterns consistent with TEP predictions. The question is whether these signatures represent physics or unmodeled systematics—a question that requires independent, blinded validation.

### 4.6 Lunar Laser Ranging: The Nordtvedt Effect

Lunar Laser Ranging (LLR) has measured the Earth-Moon distance to millimeter precision since 1969, using retroreflectors placed by Apollo astronauts. LLR provides the most precise test of the Strong Equivalence Principle through the Nordtvedt effect.

##### 4.6.1 The Nordtvedt Effect

If gravitational self-energy contributes differently to inertial and gravitational mass, the Earth and Moon would fall toward the Sun at slightly different rates, causing a polarization of the lunar orbit. The Nordtvedt parameter η quantifies this violation:

$$\eta = 4\beta_{\rm PPN} - \gamma - 3 - \frac{10}{3}\xi - \alpha_1 +
\frac{2}{3}\alpha_2$$

Current LLR solutions give $(m_G/m_I)_E$ − $(m_G/m_I)_M$ = (−0.8 ± 1.3) × $10^{-13}$, implying |η| ≲ $\text{few} \times 10^{-4}$ (conversion depends on the Earth–Moon self-energy difference; Williams et al. 2012).

**Critical Analysis:**

#### Methodological Analysis

LLR uses round-trip laser ranging: pulses travel from Earth to Moon and back. The measurement is inherently two-way, averaging over any direction-dependent propagation effects. The Nordtvedt test constrains differential free-fall of the Earth and Moon toward the Sun, and therefore places strong bounds on violations of the Strong Equivalence Principle and on any additional long-range fields that couple differently to self-gravitating bodies.

In two-metric frameworks where gravitational dynamics remain effectively GR-like in the solar-system regime, consistency with LLR requires that any additional scalar structure be screened in the solar-system environment. In TEP, this screening is provided by the continuous suppression of Temporal Shear: the environmental state around the Earth and Moon drives the field gradient (∇φ) toward zero, decoupling local clock rates from the scalar field without invoking discrete thin-shell boundaries. LLR therefore acts as a stringent constraint on the allowed coupling and screening regime, but it does not directly target the one-way loop observables or spatial clock-correlation statistics emphasized in this paper.

LLR confirms that gravity is universal for self-gravitating bodies. It does not test clock synchronization structure—the measurement involves no clocks on the Moon, only photon round-trip times.

#### Why LLR Does Not Directly Probe TEP Signatures

LLR tests orbital dynamics, which in TEP follow geodesics of the matter metric $\tilde{g}_{\mu\nu}$ — the Earth-Moon system is not decoupled from the scalar sector by metric assignment. Translated to Einstein-frame variables, the conformal coupling produces an anomalous acceleration proportional to $\beta_A\nabla\phi/M_{\rm Pl}$ acting differentially on self-gravitating bodies — precisely the channel the Nordtvedt bound constrains. LLR compatibility therefore rests on screening, not on decoupling:

- Orbital dynamics follow g̃-geodesics; in the screened solar-system regime the scalar-gradient force is suppressed through $S_\Sigma(\mathcal{E})$, so the Earth-Moon system follows effectively GR dynamics

- In the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$), photon null cones coincide with those of $g_{\mu\nu}$; on Paper 0's canonical $\sigma = 1$ reciprocal metric at $B_{\rm eff} = 0$, photons and gravitons share the same temporal-lapse causal cone under $S_{\rm grav}^{\rm local}$

- The measurement is two-way (direction-dependent effects cancel)

- The Earth-Moon system sits in a deeply screened regime where Temporal Shear vanishes continuously, suppressing any Temporal Shear signature

LLR does not directly probe the clock-sector and synchronization-structure observables that distinguish GR from TEP; it instead bounds the allowed coupling and screening regime. The proposed loop and correlation tests should be seen as complementary additions to, not replacements for, LLR and other precision tests.

### 4.7 Summary: Closed Loops That Don't Test Closure

#### What Time Dilation Tests Confirm

- Proper time depends on the worldline traversed

- Moving clocks run slow by factor γ = 1/√(1 − v²/c²)

- Clocks at higher gravitational potential run faster

- GR provides a self-consistent framework for timekeeping

#### What They Do Not Directly Probe

- Whether synchronization is path-independent

- Whether one-way light speed is isotropic

- Whether coordinate time is globally integrable

- The specific loop and correlation observables that distinguish GR from TEP

The time dilation tests confirm that time is relative—an insight. But they confirm it through proper time comparisons along reuniting worldlines, not through synchronization of permanently separated clocks. The distinction is subtle but fundamental: proper time path-dependence is universal; synchronization path-dependence is what distinguishes theories.

## 5. The Light Propagation Tests

Light propagation experiments—Shapiro delay measurements, VLBI observations, and gravitational lensing studies—probe how electromagnetic radiation traverses curved spacetime. These tests have achieved high precision in constraining the Parameterized Post-Newtonian (PPN) parameter γ. This section examines what these constraints imply.

### 5.1 The Shapiro Delay

In 1964, Irwin Shapiro predicted that radar signals passing near the Sun would experience a time delay due to spacetime curvature. The "fourth test of GR" has since been measured with increasing precision.

##### 5.1.1 The Cassini Experiment (2003)

The most precise Shapiro delay measurement used radio signals between Earth and the Cassini spacecraft during solar conjunction. The result:

$$\gamma = 1 + (2.1 \pm 2.3) \times 10^{-5}$$

This constrains the PPN parameter γ to agree with GR (γ = 1) at the 10⁻⁵ level.

**Critical Analysis:**

#### Methodological Analysis

The Cassini measurement used round-trip radio ranging: signals were transmitted from Earth to the spacecraft and transponded back. The measured quantity is the round-trip light time, not the one-way propagation time.

Round-trip measurements are inherently reciprocity-even. If the one-way speed of light differs in opposite directions (c + δ outbound, c − δ inbound), the round-trip time is:

$$t_{RT} = \frac{L}{c+\delta} + \frac{L}{c-\delta} = \frac{2Lc}{c^2 -
\delta^2} \approx \frac{2L}{c} + O\left(\frac{\delta^2}{c^2}\right)$$

The first-order direction-dependent term cancels exactly. Cassini constrains reciprocity-even effects (the PPN γ parameter) but is blind to reciprocity-odd effects (direction-dependent propagation).

##### 5.1.2 Data Reduction Concerns

The Cassini analysis required extensive corrections for systematic effects:

"Doppler calibration for Earth's troposphere... potential major error
source. We multiply y by downlink X-Band frequency... make new file for
further processing."
— Bertotti, Iess, and Tortora (2003)

The Cassini inference is conditional on an end-to-end modeling stack: a spacetime model for signal propagation in the solar system, together with tropospheric, plasma, and spacecraft dynamics models. This does not weaken the measurement; it clarifies what is being tested. The result tightly constrains γ within the assumed signal model class.

### 5.2 Very Long Baseline Interferometry (VLBI)

VLBI observations of quasars near the Sun measure the apparent deflection of radio waves by solar gravity. The deflection angle:

$$\theta = (1 + \gamma) \times \frac{2GM}{c^2 b}$$

where b is the impact parameter, has been measured to constrain γ at the 10⁻⁴ level.

**Critical Analysis:**

#### Methodological Analysis

VLBI measures the differential arrival time of radio waves at widely separated antennas. The measurement is sensitive to the angular position of the source, which shifts due to gravitational light bending.

Like Shapiro delay, this constrains the post-Newtonian gravitational/source-charge sector of the metric in the strongly screened Solar-System regime, rather than distant synchronization integrability. Under the canonical $\sigma = 1$ Causal Area Reciprocity metric (Paper 0 §2.2, §7), the conformal spatial and temporal potentials match identically ($\Psi_{\rm sp} \equiv \Phi_{\rm dyn}$), enforcing linear $\gamma_{\rm PPN} = 1$ at $B_{\rm eff}=0$, while two-branch kinetic screening suppresses active Solar-System Temporal Shear to $y_{\rm tb}(1.6\,R_\odot) = 2.16\times 10^{-8}$ and dresses the disformal PPN shift to $\delta\gamma_{\rm disf} = +4.62\times 10^{-8} B_0 \ll 2.3\times 10^{-5}$. Synchronization holonomy and distributed clock-network spatial covariance remain unprobed by two-way and single-source deflection measurements.

### 5.3 The PPN Framework and Its Limitations

The Parameterized Post-Newtonian formalism provides a systematic way to compare metric theories of gravity. The PPN metric in isotropic coordinates:

$$ds^2 = -(1 - 2U + 2\beta_{\rm PPN} U^2)c^2 dt^2 + (1 + 2\gamma U)(dx^2 + dy^2 +
dz^2)$$

where U = GM/rc² is the Newtonian potential. GR predicts $\beta_{\rm PPN} = \gamma = 1$.

##### 5.3.1 What PPN Tests Constrain

- *γ:* How much space curvature is produced by unit rest mass

- *β:* How much nonlinearity exists in the superposition of gravity

- *Other parameters:* Preferred-frame effects, conservation law violations

##### 5.3.2 What PPN Tests Cannot Constrain

The PPN framework parameterizes the post-Newtonian limit under the assumption that the same effective metric governs the sector being tested (typically solar-system dynamics and light propagation). It is therefore not a complete language for theories in which additional structure appears in the matter and clock sector while remaining effectively GR-like in the photon and gravitational sectors.

- Clock transport and synchronization are governed by an effective metric distinct from the one constrained by light-propagation observables

- Convention-independent loop observables (residual holonomy after GR subtraction) are the primary targets

- Non-local statistical structure appears in clock residuals (spatial correlations) rather than in PPN light-bending parameters

- Environment-dependent screening of the scalar field gradient (Temporal Shear) is not parameterized by PPN γ, leaving the continuous transition from screened to active-shear regimes unconstrained

In TEP, the matter metric is written in isotropic shorthand as $\tilde{g}_{\mu\nu} = A^2(\phi)g_{\mu\nu} + B_{\rm eff}\nabla_\mu\phi\nabla_\nu\phi$ and realized operatively on the canonical $\sigma = 1$ Causal Area Reciprocity branch as $\tilde{g}_{\mu\nu} = -A_{\rm loc}^2(u_{\rm grav})U_\mu U_\nu + A_{\rm loc}^{-2}(u_{\rm grav})A_{\rm sp}^2(u_{\rm drift})\Pi_{\mu\nu} + B_{\rm eff}(u_{\rm grav},\xi_{\rm grav})\bigl[\nabla_\mu\phi\nabla_\nu\phi - (U\cdot\nabla\phi)^2 U_\mu U_\nu\bigr]$. Because $\Psi_{\rm sp} \equiv \Phi_{\rm dyn}$ at $B_{\rm eff}=0$, linear PPN $\gamma_{\rm PPN} - 1 \equiv 0$ holds identically in the conformal sector while two-branch kinetic screening suppresses Solar-System scalar gradients by $P_{,X}(\xi_{\rm conj}) \sim 4.6\times 10^7$; simultaneously, the fluctuation-dressed disformal coupling $B_{\rm eff}$ is suppressed by $Z(\xi_{\rm conj})^{-1}$. Consequently, Solar-System PPN light-propagation tests leave open distributed clock-sector covariance encoded in $A_{\rm loc}(u_{\rm grav})$, active unscreened galactic refraction ($g \ll g_t$, where $M_{\rm lens}/M_{\rm dyn} \equiv 1$), and closed-loop one-way holonomy observables.

A further limitation concerns the environmental setting of PPN tests. The Cassini measurement was performed during solar conjunction, where signals passed through the Sun's deep gravitational potential. In TEP, such deep potential wells correspond to the screened regime: suppression of Temporal Shear (∇φ → 0) by environmental state and boundary conditions suppresses the active-gradient/source-charge response $S_\Sigma$; the conformal amplitude/clock response $S_A$ is a distinct projection of the same environmental state, while the Temporal Topology persists. The PPN constraint on γ therefore probes only the screened limit, where TEP predicts PPN consistency, and remains insensitive to the active-shear dilute regime where the field gradient recovers and large-scale structural effects originate.

### 5.4 The Conformal vs. Disformal Distinction

In scalar-tensor theories, the physical matter metric can differ from the gravitational metric through conformal and disformal transformations, written in isotropic shorthand as (see §1.3 and Paper 0, §2.2 for the canonical $\sigma = 1$ Causal Area Reciprocity $(A_{\rm loc}, A_{\rm sp})$ decomposition):

$$\tilde{g}_{\mu\nu} = A^2(\phi)g_{\mu\nu} + B(\phi)\nabla_\mu\phi
\nabla_\nu\phi$$

where A(φ) is the conformal factor and B(φ) is the disformal factor.

#### Causal Area Reciprocity and Clock-Sector Structure

Light propagation tests in the Solar System probe the high-gradient screened regime ($\xi \gg k^2/4$), where Causal Area Reciprocity ($\sigma = 1$, $\Psi_{\rm sp} \equiv \Phi_{\rm dyn}$) enforces linear $\gamma_{\rm PPN} = 1$ identically at $B_{\rm eff} = 0$ and kinetic screening suppresses active scalar refraction to $y_{\rm tb}(1.6\,R_\odot) = 2.16\times 10^{-8}$.

In a two-metric framework, time-dependent fluctuations of $A_{\rm loc}$ modulate distributed clock rates (and hence spatial clock-residual covariance $C_A(r)$) without violating screened Solar-System Shapiro-delay or VLBI deflection bounds, while unscreened galactic halos ($g \ll g_t$) exhibit full dynamical-equivalent lensing ($M_{\rm lens}/M_{\rm dyn} \equiv 1$). Any residual disformal cone tilt sourced by $B_{\rm eff}$ is dressed by the kinetic stiffness $Z(\xi) = 1 + k\sqrt{\xi} + 2\xi$, satisfying Cassini and GW170817 at canonical $B_0 = +1$. Two-way and single-epoch PPN light-propagation tests therefore do not probe spatial clock-correlation structure or closed-loop one-way holonomy.

### 5.5 Summary: Constraining a Different Sector

#### What Light Propagation Tests Confirm

- PPN γ = 1 to 10⁻⁵ precision

- Light bending follows GR predictions

- Shapiro delay matches GR to high accuracy

- No evidence for preferred-frame effects in light propagation

- Local Temporal Shear constraints are satisfied in the screened regime where Temporal Shear is suppressed

#### What They Cannot Test

- Clock-network spatial covariance in $A_{\rm loc}$ (unprobed by screened two-way PPN $\gamma_{\rm PPN}=1$ tests)

- Synchronization structure (requires one-way measurements)

- Direction-dependent propagation (cancels in round-trip)

- Clock-sector effects and loop/correlation observables that are not reducible to PPN light-propagation parameters

- The active-shear dilute regime where Temporal Shear recovers and the scalar field becomes cosmologically active

Light propagation tests are precision triumphs that tightly constrain the post-Newtonian light-propagation sector (e.g., γ ≈ 1) and place strong limits on any disformal cone tilt (encoded in B(φ)). In TEP, these constraints probe the screened limit where Temporal Shear is continuously suppressed in screened-source or locally constrained regimes, leaving the active-shear dilute regime—where scalar-field spatial structure and large-scale effects originate—largely unexplored. These constraints are therefore orthogonal to clock-sector observables such as spatially structured correlations in clock residuals and GR-subtracted residual holonomy $H_{\rm resid}$, which require genuinely one-way, direction-reversing configurations or density-varying environments.

## 6. The Multi-Messenger Constraints

LIGO and Virgo detected gravitational waves from the binary neutron star merger GW170817, followed (+1.74 ± 0.05) s by the gamma-ray burst GRB 170817A. This timing coincidence yields an assumption-dependent constraint on the fractional speed difference between gravitational waves and light.

### 6.1 The GW170817 Event

On August 17, 2017, the LIGO-Virgo collaboration detected gravitational waves from a binary neutron star inspiral in NGC 4993, with luminosity distance of order 40 Mpc (130 million light-years; conservative bounds use the lower end of the distance interval). The Fermi Gamma-ray Burst Monitor detected GRB 170817A approximately (+1.74 ± 0.05) s after the gravitational wave signal.

##### 6.1.1 The Speed Constraint

Interpreting the observed delay as (at least partially) a propagation-time difference yields a bound on the fractional speed difference during the trip.

$$\frac{|c_\gamma - c_g|}{c} \lesssim \text{few} \times 10^{-15}$$

The numerical bounds depend on conservative assumptions about intrinsic emission-time offsets between the gravitational-wave and gamma-ray signals. In particular, the observable directly constrains differential propagation, while the emission-time difference is astrophysically model-dependent (Abbott et al. 2017).

##### 6.1.2 The Standard Interpretation

The constraint has been used to rule out or severely constrain numerous modified gravity theories, including:

- Scalar-tensor theories with disformal coupling

- Massive gravity theories

- Lorentz-violating gravity theories

- Certain dark energy models

### 6.2 What GW170817 Constrains

**Critical Analysis:**

#### The Single-Path Problem

Both gravitational waves and gamma rays traveled the same path through spacetime from NGC 4993 to Earth. Any effect that modifies propagation along this path affects both signals identically.

The measurement constrains the differential propagation speed—how much faster or slower gravitational waves travel compared to light along the same path. It does not constrain effects that modify both signals equally.

##### 6.2.1 Conformal Transformations and Single-Path Cancellation

Understanding why GW170817 does not directly constrain TEP's conformal sector requires examining the two-metric structure explicitly. The following conformal derivation presents the canonical isotropic shorthand for the common-mode cancellation; the operative Paper 0 realization is the resolved $\sigma=1$ reciprocal $(A_{\rm loc}, A_{\rm sp})$ Causal Area Reciprocity tensor branch (Paper 0 §2.2, Appendix A5; see §1.3 and §6.3.1 below), on which electromagnetic waves and transverse-traceless gravitons share the identical principal wave operator $\Box_{\rm TEP} \equiv -(N_{\rm TEP}c)^{-2}\partial_t^2 + A_{\rm loc}^2(u_{\rm grav}(\mathbf{x}))A_{\rm sp}^{-2}(t,\mathbf{x})\gamma^{kl}\partial_k\partial_l$ at $B = 0$ (which equals $A_{\rm loc}^2 A_{\rm sp}^{-2}$ times Paper 0's normalized representation $\Box_{\rm TEP} = -(N_{\rm GR}F_{\rm TT}c)^{-2}\partial_t^2 + \gamma^{kl}\partial_k\partial_l$ with $F_{\rm TT}=A_{\rm loc}^2/A_{\rm sp}$, sharing the identical characteristic cone $c_{\rm eff} = c N_{\rm GR} A_{\rm loc}^2/A_{\rm sp}$ and differing only by an overall conformal prefactor), enforcing $c_{\rm GW}(t,\mathbf{x}) = c_\gamma(t,\mathbf{x})$ at every spacetime event.

#### The Two-Metric Structure (Isotropic Conformal–Disformal Shorthand and Resolved Foliation)

In the isotropic conformal–disformal shorthand of TEP, the two metrics take the form:

Gravitational metric (Einstein frame):

$$g_{\mu\nu}^{\text{GW}} = g_{\mu\nu}$$
In the canonical Einstein-frame shorthand, gravitational waves propagate on null geodesics of $g_{\mu\nu}$.

Electromagnetic / matter metric (Jordan frame):

$$g_{\mu\nu}^{\text{EM}} = A^2(\phi) g_{\mu\nu}^{\text{GW}} + B(\phi) \nabla_\mu\phi \nabla_\nu\phi$$
Photons propagate on null geodesics of $\tilde{g}_{\mu\nu}$. In the canonical Causal Area Reciprocity decomposition of Paper 0 (§2.2), $\tilde{g}_{\mu\nu} = -A_{\rm loc}^2(u_{\rm grav})U_\mu U_\nu + A_{\rm loc}^{-2}(u_{\rm grav})A_{\rm sp}^2(u_{\rm drift})\Pi_{\mu\nu} + B_{\rm eff}(u_{\rm grav},\xi_{\rm grav})\bigl[\nabla_\mu\phi\nabla_\nu\phi - (U\cdot\nabla\phi)^2 U_\mu U_\nu\bigr]$, where both photons and TT gravitons propagate on the shared cone ($F_{\rm TT}=A_{\rm loc}^2/A_{\rm sp}$) with local coordinate speed $c_{\rm eff}(t,\mathbf{x}) = c\,N_{\rm GR}(\mathbf{x})A_{\rm loc}^2(\mathbf{x})/A_{\rm sp}(t,\mathbf{x})$ when $B_{\rm eff}=0$.

The conformal factor $A(\phi) = \exp(\beta_A\phi/M_{\rm Pl})$ rescales the clock rate uniformly, while the disformal factor B(φ) introduces direction-dependent light-cone modifications between the two sectors.

##### 6.2.2 The Flight Time Calculation

Consider a signal (gravitational wave or photon) traveling from source S to detector D along a null geodesic. The coordinate flight time is:

$$T = \int_S^D dt = \int_S^D \frac{dl}{c_{\text{eff}}}$$

where $c_{\rm eff}$ is the effective propagation speed in the relevant metric.

**Critical Analysis:**

#### Gravitational Wave Flight Time

For gravitational waves propagating on $g_{\mu\nu}^{\rm GW}$:

$$T_{\text{GW}} = \int_S^D \frac{dl}{c}$$
where c is the coordinate speed of light in the Einstein frame.

#### Photon Flight Time (Conformal Only, B = 0)

For photons propagating on $g_{\mu\nu}^{\text{EM}} = A^2(\phi) g_{\mu\nu}^{\text{GW}}$:

$$T_\gamma = \int_S^D \frac{A(\phi) \, dl}{c \times A(\phi)} = \int_S^D \frac{dl}{c} = T_{\text{GW}}$$
The conformal factor A(φ) cancels in the differential time-of-flight observable under specific operational assumptions:

- Co-spatial Endpoints: Source S and Detector D are identical for both signals.

- Same Clock Standards: The flight time is measured using the same matter-sector clock definition at the detector.

- Null Path Invariance: Conformal transformations preserve the null character of geodesics ($ds^2 = 0 \iff A^2(\phi)\,ds^2 = 0$).

- Emission-Time Nuisance: Intrinsic emission delays are treated as nuisance parameters to be modeled or marginalized.

Under these conditions, the observed EM–GW arrival-time difference is insensitive to purely conformal rescalings of the metric along the shared path. The empirical constraint therefore applies to differential propagation effects (for example, disformal cone tilts), not to common-mode rescalings.

#### Why Conformal Coupling Cancels

Under a conformal transformation $\tilde{g}_{\mu\nu} = A^2(\phi)g_{\mu\nu}$:

- Null geodesics remain null: If $g_{\mu\nu}k^\mu k^\nu = 0$, then $\tilde{g}_{\mu\nu}k^\mu k^\nu = A^2(\phi)\times 0 = 0$

- Proper length scales: dl̃ = A(φ) dl

- Proper time scales: dτ̃ = A(φ) dτ

- Physical speed invariant: c̃ = dl̃/dτ̃ = c

This cancellation concerns the differential arrival-time observable for two signals that follow the same null trajectory and are time-stamped by the same detector clock standard. In that configuration, a purely conformal rescaling does not generate a measurable EM–GW time-of-flight difference.

##### 6.2.3 The Disformal Contribution

The disformal term $B(\phi)\nabla_\mu\phi\nabla_\nu\phi$ does modify the relative propagation:

$$c_\gamma^2 = c^2 \left[1 - \frac{B(\phi)}{A^2(\phi)}(\partial\phi)^2\right] \quad \text{(schematic parameterization)}$$

This introduces a genuine speed difference:

$$\Delta T = T_\gamma - T_{\text{GW}} \approx \frac{L}{2c} \frac{B(\phi)}{A^2(\phi)}(\partial\phi)^2$$

GW170817's observed coincidence (after accounting for astrophysical emission-time uncertainties) implies that any net differential propagation delay accumulated over the propagation distance must be small. Operationally, the observation bounds the fractional speed difference at the $\text{few} \times 10^{-15}$ level under standard emission-time assumptions.

This is a real constraint on the disformal sector. It does not directly constrain the conformal factor A(φ) alone.

#### Single-Path Cancellation: Summary

| Sector / Channel | Effect on Observable | GW170817 Constraint |
|---|---|---|
| Conformal A(φ): Arrival Timing | Cancels identically ($T_\gamma = T_{\text{GW}}$ along shared null path) | Unconstrained by differential arrival time |
| Conformal A(φ): Luminosity Distance | Rescales distance ratio $d_L^{\text{GW}}/d_L^{\text{EM}} \sim A(z)$ at propagation level | Constrained in principle via standard sirens; $\vert A(z) - 1\vert  \sim 0.01$ at $z \approx 0.01$ sits well within $\sim 15\%$ observational distance uncertainty |
| Disformal B(φ): Relative Speed | Modifies relative propagation speed via directional cone deformation | $\vert c_\gamma - c_g\vert /c$ bounded at few $\times 10^{-15}$ (emission-model dependent) |

In a two-metric framework, the conformal factor A(φ) can modify matter-sector proper-time standards and thereby support spatial structure in clock residuals, while remaining invisible to single-path EM–GW arrival-time comparisons. However, the conformal sector enters multi-messenger astrophysics through the distance channel: standard-siren measurements probe the luminosity-distance ratio $d_L^{\text{GW}}/d_L^{\text{EM}} \sim A(z)$. For GW170817 at $z \approx 0.0099$, the predicted conformal excursion $|A(z) - 1| \sim 0.01$ is small compared to the $\sim 15\%$ observational distance uncertainty, leaving the conformal sector unconstrained by existing single-event siren data while establishing an explicit target for future multi-messenger ensembles. By contrast, any disformal cone tilt sourced by B(φ) produces a differential propagation effect directly constrained by the GW170817 arrival-time coincidence. A residual synchronization holonomy beyond modeled GR loop effects ($H_{\rm resid}$) vanishes in the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or in a frame comoving with $U_\mu$, whereas on Paper 0's canonical $\sigma = 1$ reciprocal metric a zero-parameter sidereal kinematic-reciprocal floor persists even at $B_{\rm eff} = 0$ ($3.83\times 10^{-21}$ s reference; $5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s MEO), supplemented by an orthogonal solar-diurnal disformal signal when $B_{\rm eff} \neq 0$ (§8.2.3).

##### 6.2.4 The Common-Mode Cancellation

GW170817-type constraints compare two signals that traverse essentially the same spacetime path and are time-stamped by clocks in the matter sector at the detector. Any common-mode rescaling of the local proper-time standard cannot be isolated by an EM–GW arrival-time comparison along a single path. The observable is therefore primarily sensitive to differential propagation effects, such as a disformal cone tilt.

### 6.3 What Would Constrain Clock-Sector Structure?

To constrain clock-sector structure (including spatial correlations) and to test for non-exact time transport beyond modeled GR loop effects, one needs measurements that do not reduce to single-path, common-mode comparisons:

##### 6.3.1 Multipath Configurations

Gravitational lensing produces multiple images that traverse different paths through the scalar field. Under isotropic conformal rescaling $\tilde g_{\mu\nu}=A^2(\phi)g_{\mu\nu}$, where spatial rulers stretch by $A^2(\phi)$ alongside clocks, $A^2(\phi(x))$ cancels out of $d\tilde s^2=0$ at every intermediate point along the ray (Paper 19), leaving only the Planck-suppressed scalar stress tensor ($\kappa_\phi\simeq6.5\times10^{-6}$ on the selected two-branch sector; Paper 19). Under the canonical $\sigma=1$ reciprocal light-cone metric $\tilde g_{\mu\nu}=-A_{\rm loc}^2(u_{\rm grav}(\mathbf x))U_\mu U_\nu+A_{\rm loc}^{-2}(u_{\rm grav}(\mathbf x))A_{\rm sp}^2(u_{\rm drift}(t,\mathbf x))\Pi_{\mu\nu}$ ($U_\mu\equiv-\nabla_\mu\theta/\sqrt{-(\nabla\theta)^2}$) — where the $(3+1)$ ADM spacetime lapse rescales as $N_{\rm TEP}(x)=A_{\rm loc}(u_{\rm grav}(x))N_{\rm GR}(x)$ and the reciprocal spatial 3-metric $\tilde\gamma_{ij}=A_{\rm loc}^{-2}(u_{\rm grav})\gamma_{ij}$ enforces $\Psi_{\rm sp}\equiv\Phi_{\rm dyn}$ — intermediate clock rates between source and observer do not cancel: every point $x$ along the ray contributes its local temporal depth $-2\beta_A u_{\rm grav}(x)$ directly to the refractive index $n(x)\simeq 1-2\Phi_N(x)/c^2-2\beta_A u_{\rm grav}(x)=1-2\Phi_{\rm dyn}(x)/c^2$ ($M_{\rm lens}/M_{\rm dyn}\equiv 1$, zero gravitational slip $\gamma_{\rm SMP} \equiv 1$), giving the scalar potential contribution at the supplied Refsdal image positions (+330.9 d on the canonical $\sigma=1$ sheet normalization and +443.2 d on the $\sigma=1$ ray normalization; Paper 19), decomposing the archived GLAFIC v3 SN Refsdal Fermat potential at integrated $f_b=0.135$ with zero CDM ($365.7$ d stationary-point / $367.2$ d observed-position at $H_0=66.70$ vs. $376.0\pm5.6$ d observed) alongside a delay-free five-image HST/JWST astrometric Fermat reconstruction and self-consistent Einstein-ring closure on SN 2025wny (Mörtsell et al. 2026's space-based $H_0=66.7^{+7.6}_{-6.3}\ {\rm km\,s^{-1}\,Mpc^{-1}}$ matching Paper 18's $68.18$ within $0.19\sigma$; Papers 0, 19), and reproducing the Bullet Cluster galaxy-peak convergence and gas-dominant peak relocation (with the algebraic QUMOND implementation agreeing to $2.49\%$ RMS against a numerical solution of the full nonlinear 3D convex AQUAL PDE on a $64^3$ grid; Paper 4) from baryons and the selected two-branch action $P_{,X}=k\sqrt\xi+2\xi$, while preserving $c_{\rm GW}=c_\gamma$ identically on the shared temporal-lapse cone.

At the strong-field compact-object frontier, the same $\sigma = 1$ Causal Area Reciprocity identity closes asymmetric pulsar–white dwarf dipole radiation and triple-system Strong Equivalence Principle bounds (Paper 0 §7). Because the matter variation with respect to $u_{\rm grav}$ satisfies $q_{\rm scalar} - m_{\rm Tolman} = 3 A_{\rm loc}^{1-3\sigma} \tilde{p} (\sigma - 1) \equiv 0$ identically at $\sigma = +1$, relativistic TOV neutron stars and white dwarfs carry zero unscreened Brans–Dicke sensitivity mismatch ($|1 - d\ln M_{\rm ADM}/d\ln A|_{N_b}| \lesssim 10^{-12}$, with two-branch interior backreaction bounded to $|\delta s_{\rm inhom}| \le 6.53\times 10^{-15}$). Across PSR J1738+0333, PSR J0348+0432, PSR J0737-3039, and PSR J0437-4715, transmitted dipole scalar charges clear observational $\dot{P}_b$ bounds by $54.7\times$ to $542.4\times$ on the conservative $\lambda_{\rm Cassini}$ branch ($9.17\times 10^5\times$ to $9.10\times 10^6\times$ on $\lambda_{\rm ref}$), while the PSR J0337+1715 hierarchical triple-pulsar SEP limit ($|\Delta| < 2.6\times 10^{-6}$) is satisfied with a $9.15\times 10^9\times$ margin.

##### 6.3.2 Statistical Correlations

If the scalar field has spatial structure ⟨φ(x)φ(x')⟩ ~ exp(−r/λ), clocks at different locations will exhibit correlated fluctuations. This is the signature suggested by exploratory GNSS analysis—distance-structured correlations in clock behavior.

Single-path measurements like GW170817 do not directly probe this structure because they sample only one realization of the field along one path. The proposed spatial-correlation and loop tests should be seen as complementary additions to, not replacements for, multi-messenger constraints.

##### 6.3.3 Closed-Loop Holonomy

The experimentally relevant quantity is a GR-subtracted residual holonomy $H_{\rm resid}$, defined from one-way time transfer around a direction-reversing closed loop after subtracting modeled GR loop effects (Sagnac, Shapiro, and gravito-magnetic contributions). In the isotropic-conformal shorthand ($\sigma = -1$, $\tilde g_{\mu\nu} = A^2 g_{\mu\nu}$, $B = 0$) or in a frame comoving with the cosmic synchrony vector $U_\mu$, the A(φ) contribution is an exact gradient and yields $H_{\rm resid} = 0$ on simply connected domains. On Paper 0's canonical $\sigma = 1$ reciprocal metric, however, the longitudinal foliation piece $(A_{\rm loc}^{-2}A_{\rm sp}^2 - A_{\rm loc}^2)U_\mu U_\nu$ generates a zero-parameter kinematic-reciprocal sidereal holonomy floor even at $B_{\rm eff} = 0$ ($|H_{\rm resid}| = 3.83 \times 10^{-21}$ s on the 2,000 km reference loop; $5.08 \times 10^{-21}\text{–}1.51 \times 10^{-20}$ s on MEO triangles) driven by Earth's $369.82$ km s$^{-1}$ motion relative to $U_\mu$, while transverse derivative-disformal coupling $B_{\rm eff} \neq 0$ adds an orthogonal solar-gradient-locked diurnal channel (§8.2.3).

No single-path multi-messenger observation can probe $H_{\rm resid}$ because the signals travel from source to detector, not around direction-reversing closed loops.

### 6.4 The Broader Multi-Messenger Context

##### 6.4.1 Future Events

Additional multi-messenger detections will improve statistics but not change the fundamental limitation: single-path measurements constrain differential propagation, not common-mode effects.

##### 6.4.2 Strongly Lensed Events

A gravitationally lensed multi-messenger event would provide genuinely new information. If gravitational waves and electromagnetic signals from the same source arrive via different lensed paths, their relative timing probes the scalar field structure along different trajectories.

Such events are rare but would be transformative for constraining conformal coupling.

### 6.5 Summary: The Disformal Constraint

#### What GW170817 Confirms

- Under standard emission-time assumptions, the GW–EM speed difference is bounded at the few × 10⁻¹⁵ level

- Disformal coupling B(φ) is tightly constrained

- Lorentz violation in the gravity sector is bounded

- Massive graviton scenarios are excluded or constrained

#### What It Cannot Test

- Conformal coupling A(φ) in arrival timing (preserves null cone and cancels in $T_\gamma - T_{\rm GW}$; constrained only through distance ratio $d_L^{\rm GW}/d_L^{\rm EM}$)

- Common-mode time dilation along the path

- Spatial structure of scalar fields

- Synchronization holonomy (requires closed loops)

- Clock-sector correlation structure or residual loop observables ($H_{\rm resid}$)

GW170817 is a landmark observation that opened the era of multi-messenger astronomy. Its constraints on modified gravity are real and important—for the disformal sector. Single-path EM–GW coincidence measurements primarily constrain differential propagation (for example, disformal cone tilts) and do not directly probe clock-sector correlation structure or GR-subtracted residual holonomy $H_{\rm resid}$, which require multipath or direction-reversing closed-loop configurations. This is a statement about measurement geometry, not a criticism of the experimental achievement.

## 7. The Resonator Tests

Optical and microwave resonator experiments—descendants of the Michelson-Morley experiment—have achieved high precision in testing Lorentz invariance. Modern cavity experiments constrain anisotropy in the speed of light at the $10^{-18}$ level. This section examines the logical structure of these null results.

### 7.1 The Michelson-Morley Experiment (1887)

The Michelson-Morley experiment sought to detect Earth's motion through the luminiferous aether by measuring the difference in light travel time along perpendicular arms of an interferometer. The null result—no fringe shift as the apparatus rotated—is celebrated as disproving the aether and motivating special relativity.

**Critical Analysis:**

#### Methodological Analysis

The interferometer measures the round-trip travel time difference between two perpendicular paths. Light travels out and back along each arm, and the interference pattern depends on the path length difference.

This is a two-way, closed-path measurement. If the one-way speed of light is c + v in one direction and c − v in the opposite direction, the round-trip time is:

$$t = \frac{L}{c+v} + \frac{L}{c-v} = \frac{2Lc}{c^2 - v^2}$$
The first-order direction-dependent term cancels. The experiment is sensitive only to second-order effects (v²/c²), which special relativity predicts to be exactly compensated by length contraction.

##### 7.1.1 What Michelson-Morley Tests

The null result confirms that the two-way speed of light is isotropic to high precision. It does not test whether the one-way speed is isotropic—that would require synchronized clocks at the endpoints, introducing the synchronization convention problem.

#### The Two-Way Isotropy Theorem

Any theory in which the round-trip speed of light is c (regardless of direction) will produce a null result in Michelson-Morley type experiments. This includes theories where the one-way speed is anisotropic but the anisotropy cancels in round trips.

### 7.2 The Kennedy-Thorndike Experiment (1932)

Kennedy and Thorndike modified the Michelson-Morley setup to have unequal arm lengths, testing whether the interference pattern changed as Earth's velocity varied over the year. The null result constrains time dilation effects.

**Critical Analysis:**

#### Methodological Analysis

Like Michelson-Morley, this is a two-way measurement. The unequal arms introduce sensitivity to time dilation (how clock rates depend on velocity), but the measurement remains a comparison of round-trip times.

The null result confirms that time dilation and length contraction combine consistently—the Lorentz transformation is self-consistent. It does not probe synchronization structure.

### 7.3 Modern Cavity Experiments

Contemporary experiments use cryogenic optical or microwave cavities to achieve high precision. The resonance frequency of a cavity depends on its length and the speed of light:

$$f = \frac{nc}{2L}$$

where n is the mode number. By comparing cavities oriented in different directions, or monitoring a single cavity as Earth rotates, anisotropy in c can be constrained.

##### 7.3.1 Precision Achievements

Modern experiments have achieved constraints on Lorentz violation at high levels:

| Experiment | Year | Constraint on Δc/c |
|---|---|---|
| Brillet & Hall | 1979 | 10⁻¹⁵ |
| Müller et al. | 2003 | 10⁻¹⁵ |
| Herrmann et al. | 2009 | 10⁻¹⁷ |
| Nagel et al. | 2015 | 10⁻¹⁸ |

##### 7.3.2 The Closed-Path Limitation

**Critical Analysis:**

#### What Cavities Measure

A cavity resonance involves light bouncing back and forth between mirrors. The resonance condition f = nc/(2L) averages the forward and backward propagation speeds:

$$f = \frac{n}{L/c_{\text{forward}} + L/c_{\text{backward}}} = \frac{n \times c_{\text{forward}} \times c_{\text{backward}}}{L(c_{\text{forward}} + c_{\text{backward}})}$$
If $c_{\rm forward} = c + \delta$ and $c_{\rm backward} = c - \delta$, then:

$$f \approx \frac{nc}{2L} \times \left[1 - \frac{\delta^2}{c^2}\right]$$
The first-order anisotropy cancels. Cavity experiments constrain second-order (and higher) Lorentz violation but are blind to first-order direction-dependent effects.

### 7.4 The Standard Model Extension (SME) Framework

Modern Lorentz violation tests are interpreted within the Standard Model Extension, which parameterizes all possible Lorentz-violating terms in the Standard Model Lagrangian. Cavity experiments constrain specific SME coefficients.

##### 7.4.1 What SME Tests Constrain

- Anisotropy in the two-way speed of light

- Preferred-frame effects in electromagnetism

- CPT violation in photon propagation

##### 7.4.2 What SME Tests Cannot Constrain

- One-way speed anisotropy (convention-dependent)

- Synchronization structure (requires one-way measurements)

- Effects that preserve two-way isotropy while violating one-way isotropy

### 7.5 The Sagnac Effect: A Partial Exception

The Sagnac effect—the phase shift in a rotating interferometer—is sometimes cited as measuring one-way light speed. In a rotating ring interferometer, counter-propagating beams accumulate different phases:

$$\Delta\Phi = \frac{8\pi A\Omega}{\lambda c}$$

where A is the enclosed area and Ω is the rotation rate.

**Critical Analysis:**

#### The Sagnac Subtlety

The Sagnac effect does involve direction-dependent propagation, but in a rotating frame. The effect is fully explained by the non-inertial nature of the rotating reference frame—it does not probe one-way light speed in an inertial frame.

More importantly, the Sagnac interferometer is still a closed-path device. Both beams traverse the same closed loop (in opposite directions) and recombine at the same point. The measurement is of the path integral ∮ v·dl around the loop, not of one-way propagation.

### 7.6 Summary: Isotropy of What, Exactly?

#### What Resonator Tests Confirm

- Two-way speed of light is isotropic to 10⁻¹⁸

- No preferred frame in electromagnetic phenomena (two-way)

- Lorentz invariance holds for closed-path measurements

- SME coefficients for photon sector are tightly bounded

#### What They Cannot Test

- One-way speed isotropy (convention-dependent)

- Synchronization structure (requires separated clocks)

- Effects that cancel in round trips

- Conformal-limit TEP predictions (which preserve two-way isotropy)

The resonator tests confirm that the laws of electromagnetism are the same in all directions—for round-trip measurements. This is a constraint on Lorentz violation. But it is not a constraint on synchronization structure, which requires genuinely one-way measurements that resonator experiments cannot provide.

Purely conformal TEP preserves two-way photon isotropy. The disformal sector is different. For B ≠ 0, the photon phase speed contains an even-parity orientation dependence proportional at leading order to (B/A²)(n̂·∇φ)². This contribution is unchanged under n̂ → -n̂ and therefore survives round-trip propagation. Rotating optical-cavity Michelson-Morley/Kennedy-Thorndike experiments consequently constrain the orientation-dependent component of the local disformal deformation — specifically the component of ∇φ whose projection onto the cavity axis varies over sidereal and annual cycles. A strictly radial terrestrial gradient produces a constant offset rather than a rotational modulation, so the leading constrained contributions are the solar and galactic gradients at Earth. This coordinate propagation anisotropy establishes the even-parity contribution available to a resonator measurement; its conversion into an experimentally measured frequency ratio depends on the concurrent response of the cavity spacer material, reference oscillator, and optical path under universal matter coupling to $\tilde{g}_{\mu\nu}$, so the quoted cavity constraints apply specifically to the surviving differential response. Rotating optical-cavity tests remain insensitive, however, to the distinct odd/non-exact synchronization holonomy $H_{\rm resid}$ targeted by direction-reversing closed-loop clock experiments.

## 8. What Would Actually Discriminate?

The preceding sections have established that canonical precision tests of GR share common methodological limitations: two-way measurements, local comparisons, single-path configurations, and theory-laden data reduction. This section proposes experiments that could genuinely discriminate between GR and TEP.

The following proposals are ordered by increasing baseline length and technological ambition, from terrestrial triangles to interplanetary loops.

### 8.1 Notation Summary

The discriminating tests that follow involve several key quantities from the TEP framework. For clarity, the primary notation used throughout this paper is summarized below.

#### Key TEP Quantities

| Symbol | Definition | Role in Discrimination |
|---|---|---|
| $C_A(x,x')$ | Covariance of conformal-factor fluctuations: $\langle \delta\ln A(x) \, \delta\ln A(x') \rangle$ | Characterizes spatial correlations in clock residuals; measured through GNSS and optical clock networks |
| $\lambda_T$ | Temporal Topology correlation length (characteristic scale of $C_A$ decay with distance) | Empirical span across GNSS constellation products: $10^3$–$10^4$ km (e.g. $L_c \approx 4{,}200$ km in GPS, $1{,}925 \pm 123$ km in MGEX); empirical span bounds cross-network consistency outside 500–20,000 km |
| $\kappa_X$ | Observable response coefficient for measurement channel $X$ | Relates field fluctuations to observable residuals; distinguishes channel-specific sensitivity from microscopic coupling |

The correlation function $C_A$ and its characteristic scale $\lambda_T$ are central to conformal-sector predictions. The response coefficients $\kappa_X$ parameterize how each experimental channel (clocks, interferometers, propagation) couples to the underlying field structure.

### 8.2 The Triangle Holonomy Test

The most direct test of synchronization integrability is the measurement of holonomy around a closed loop using one-way signals. This test must explicitly distinguish TEP holonomy from the well-known Sagnac effect.

##### 8.2.1 Formal Definition: The Loop Observable

The loop observable $H$ is defined operationally as a concrete estimator constructed from time-tagged data. Consider three stations $i \in \{A, B, C\}$ exchanging optical pulses.

#### The Estimator

Let $\tau_i(t)$ be the proper time reading of clock $i$ at coordinate time $t$. A pulse emitted by $A$ at $\tau_A^e$ is received by $B$ at $\tau_B^r$. The raw one-way interval is $\Delta_{AB} = \tau_B^r - \tau_A^e$.

The Raw Loop Holonomy is the directional difference of the sum of intervals around the loop:

$$H_{\rm raw} \equiv \oint_{\circlearrowright} \Delta_{ij} - \oint_{\circlearrowleft} \Delta_{ji} = (\Delta_{AB} + \Delta_{BC} + \Delta_{CA}) - (\Delta_{AC} + \Delta_{CB} + \Delta_{BA})$$

Because a time-reversal-odd circulation flips sign under loop reversal ($H_{\circlearrowleft} = -H_{\circlearrowright}$), this counter-propagating difference estimator yields twice the single-orientation circulation: $H_{\rm resid} = H_{\circlearrowright} - H_{\circlearrowleft} = 2 H_{\circlearrowright}$. Throughout Sections 8.2, 8.7, and 8.8, both the single-orientation circulation $H_{\circlearrowright}$ and the operational direction-reversed difference $H_{\rm resid} = 2 H_{\circlearrowright}$ are reported explicitly on the exact proposed geometry (`results/meo_holonomy_benchmarks.json`).

**Critical Analysis:**

#### Decomposition, Invariance, and Clock Drift

1. Invariance to Constant Clock Offsets: Let each clock have a constant offset $\delta_i$ from coordinate time: $\tau_i(t) = t + \delta_i$. The term $\delta_i$ appears in one emission and one reception term in each direction. In $\circlearrowright$: $(\delta_B - \delta_A) + (\delta_C - \delta_B) + (\delta_A - \delta_C) = 0$. 
Thus, $H_{\rm raw}$ is strictly invariant to constant clock synchronization errors.

2. Clock Drift and Rate Variations: If clocks exhibit fractional frequency drifts or linear rates $\dot{\delta}_i \equiv d_i$, the uncancelled residual depends on link asymmetry and the six-link round-circuit duration $T_{\rm loop} = 0.274\text{–}0.290$ s for the 20,000 km MEO triangle ($1{,}000\text{–}3{,}000$ km ground baseline; single-orientation duration $0.137\text{–}0.145$ s). Over characteristic slant-link durations $\Delta t_{\rm link} \approx 0.067$ s, optical lattice clocks with fractional instability $d \sim 10^{-18}$ contribute an uncancelled drift residual $H_{\rm drift} \sim d \cdot \Delta t_{\rm link} \sim 0.07\text{–}0.3$ as.

3. Decomposition: The observable decomposes into physical, systematic, and drift terms:

$$H_{\rm raw} = H_{\text{Sagnac}} + H_{\text{Shapiro}} + H_{\text{GM}} + H_{\text{atm}} + H_{\text{inst}} + H_{\text{drift}} + H_{\rm TEP}$$

- $H_{\text{Sagnac}} \propto \mathbf{\Omega} \cdot \mathbf{A}$: Earth rotation (dominant, $\sim 100$ ns).

- $H_{\text{Shapiro}} \propto \sum GM/r$: Gravitational delay (cancels if path $AB$ same as $BA$, but nonzero if spacecraft motion makes paths differ).

- $H_{\text{GM}}$: Gravito-magnetic/Lense-Thirring effects ($\sim 10^{-17}$ s).

- $H_{\text{atm}}$: Non-reciprocal atmospheric delays (requires dual-frequency/radiometry).

- $H_{\text{inst}}$: Non-reciprocal instrumental delays (fiber loops, transponders).

- $H_{\text{drift}}$: Uncancelled clock frequency drift during the loop transit ($\sim 0.1$–$0.5$ as for $10^{-18}$ stability).

- $H_{\rm TEP}$: The signal of interest (residual synchronization holonomy).

The experimental challenge is to model or control the non-TEP terms to isolate the residual synchronization holonomy.

#### Measurement Recipe

- Record emission and reception time tags for each directed link (A→B, B→C, C→A and reverse)

- Compute $H_{\rm raw}$ from tags using the estimator definition above

- Model $H_{\rm GR}$ using ephemerides, Earth-orientation parameters, and propagation models

- Compute $H_{\rm resid} = H_{\rm raw} - H_{\rm GR}$

- Repeat across geometries chosen to hold Sagnac projection fixed while varying field-gradient sensitivity

- Report residual scaling with geometry; publish nuisance-model sensitivity

#### GR Prediction

In GR, after subtracting the modeled loop contributions $H_{\rm GR}$, the residual satisfies $H_{\rm resid} = 0$ (up to measurement uncertainty).

#### TEP Prediction

In the isotropic-conformal shorthand ($\sigma = -1$, $\tilde g_{\mu\nu} = A^2 g_{\mu\nu}$, $B = 0$) or in a frame comoving with the cosmic synchrony vector $U_\mu$, the A(φ) contribution to time transport is an exact gradient and yields $H_{\rm resid} = 0$ once GR loop effects are subtracted. On Paper 0's canonical $\sigma = 1$ reciprocal metric, even at $B_{\rm eff} = 0$ the longitudinal foliation coupling generates a zero-parameter sidereal kinematic-reciprocal holonomy floor ($|H_{\rm resid}| = 3.83 \times 10^{-21}$ s on the 2,000 km reference loop; $5.08 \times 10^{-21}\text{–}1.51 \times 10^{-20}$ s on MEO triangles) via Earth's motion relative to $U_\mu$. Adding transverse derivative-disformal coupling $B_{\rm eff}(\phi, X) \neq 0$ introduces an orthogonal solar-gradient-locked diurnal contribution ($1.13 \times 10^{-20}\text{–}9.80 \times 10^{-20}$ s on MEO triangles at $Z$-dressed $B_0 = +1$) whose magnitude scales with loop geometry and local field gradients (§8.2.3).

##### 8.2.2 Distinguishing TEP Holonomy from Sagnac Effect

A skeptic will immediately note that any closed loop on a rotating Earth measures the Sagnac effect ($\Delta t = 4A\Omega/c^2$). The triangle holonomy test must explicitly distinguish TEP effects from Sagnac rotation.

**Critical Analysis:**

#### Geometric vs Rotational Signatures

Sagnac Effect:

- Area-dependent: $\Delta t_{Sagnac} = 4A\Omega/c^2$ where A is the enclosed area

- Rotation-axis dependent: Proportional to Earth's rotation rate $\Omega$

- Direction: Fixed sign determined by right-hand rule with rotation axis

- Magnitude: Order picoseconds for terrestrial-scale triangles (configuration-dependent)

Residual Holonomy (TEP target):

- Area/path-dependent: The leading synchronization kernel is $\delta\tilde{\sigma}_\mu \simeq - \frac{B M_{\rm Pl}^2}{A^2\beta_A^2} (u\cdot\Sigma)P_\mu^\nu\Sigma_\nu$ (depends on loop flux, observer motion, and path geometry)

- Field-gradient dependent: Proportional to scalar field gradient and disformal coupling

- Geometry: Optimized by large vertical or orbital loops sampling field gradients

- *Magnitude:* Evaluating Paper 0's converged reduced-connection diagnostic (Appendix E, R6; `scripts/compute_meo_holonomy_benchmarks.py`) on the proposed 20,000 km MEO geometry ($1{,}000\text{–}3{,}000$ km ground arc) yields an unscreened reduced-connection reference $|H_{\circlearrowright}| = 9.16\times 10^{-14}$ to $8.08\times 10^{-13}$ s and a direction-reversed estimator reference $|H_{\rm resid}| = 2|H_{\circlearrowright}| = 1.83\times 10^{-13}$ to $1.62\times 10^{-12}$ s ($T_{\rm loop} = 0.274\text{–}0.290$ s) at $B_0 = +1$ (for comparison, Paper 0's 2,000 km / $60^\circ$ R6 reference loop gives $|H_{\circlearrowright}| = 4.33\times 10^{-13}$ s and $|H_{\rm resid}| = 8.66\times 10^{-13}$ s over $T_{\rm loop} = 0.102$ s). Under Paper 0's kinetically dressed disformal EFT closure ($\Lambda_T = \sqrt{M_{\rm Pl}H_{\rm drift}/c} = 1.91$ meV, $B_{\rm eff}(u_{\rm grav},\xi_{\rm grav}) = (\Lambda_T^4 Z(\xi_{\rm grav}))^{-1} B_0 b(u_{\rm grav})$ with two-branch fluctuation stiffness $Z(\xi) = 1 + k\sqrt{\xi} + 2\xi$), canonical $B_0 = +1$ clears ray-integrated Cassini Doppler at $1.6\,R_\odot$ by $498\times$ ($\delta\gamma_{\rm disf} = +4.62\times 10^{-8}$, $B_0 \le 498.3$), Cassini Shapiro by $18.1\times$ ($B_0 \le 18.1$), Solar-circle GW170817 ($B_0 \le 2.76$), and 40 Mpc two-halo GW170817 ($B_0 \le 86.6$), while predicting a direct $Z(\xi)$-dressed Gauss-flux-gradient benchmark holonomy $|H_{\circlearrowright}| = 1.27\times 10^{-20}$ s ($|H_{\rm resid}| = 2.54\times 10^{-20}$ s; algebraic-depth-proxy diagnostic $3.66\times 10^{-20}$ s / $7.32\times 10^{-20}$ s) on the 2,000 km / $60^\circ$ reference loop and $|H_{\circlearrowright}| = 5.66\times 10^{-21}$ to $4.90\times 10^{-20}$ s ($|H_{\rm resid}| = 1.13\times 10^{-20}$ to $9.80\times 10^{-20}$ s) across the 20,000 km MEO $1{,}000\text{–}3{,}000$ km triangles (whereas an undressed $Z=1$ control capped by Cassini Doppler at $B_0 \le 1.85\times 10^{-5}$ gives $|H_{\circlearrowright}| \le 8.01\times 10^{-18}$ s and $|H_{\rm resid}| \le 3.39\times 10^{-18}$ to $2.99\times 10^{-17}$ s across the MEO triangles). Direction-reversed $\mathrm{CW} - \mathrm{CCW}$ loop differencing is therefore essential to cancel common-mode link delays and Sagnac systematics. Paper 16's artifact-excluded J0437 phase-closure detection is a distinct single-sightline observable, not a continuous nanosecond delay claim; its transfer calibration and independent replication remain open, so the direct $10^{-18}\text{–}10^{-20}$ optical-clock test remains necessary.

The numerical values quoted below are order-of-magnitude forecasts intended to clarify the experimental scale. In practice, the effective Sagnac term and the achievable subtraction residual depend on loop geometry, ephemerides and Earth-orientation modeling, link non-reciprocity control, and the time-transfer calibration strategy.

##### 8.2.3 The Large-Area Strategy

Contrary to "zero-area" approaches that eliminate signal along with noise, the original TEP framework (Paper 0) emphasizes that the holonomy $H$ scales with the loop area (flux of the time-transport curvature). To maximize the signal-to-noise ratio, a Large-Area MEO Strategy is proposed:

#### Ground-Satellite-Ground Triangle

Configure stations A and B on the ground separated by 1000–3000 km, with a Medium Earth Orbit (MEO) satellite S completing the triangle ($A \to S \to B \to A$):

- Large Area: The loop extends to ~20,000 km altitude, enclosing a vast area to maximize TEP flux.

- Sagnac Modeling: The large Sagnac term is modeled and subtracted using precise IERS Earth orientation parameters (EOP) and GNSS/SLR ephemerides.

- TEP Discriminator: A non-zero residual $H_{\rm resid}$ after Sagnac subtraction.

- Implementation: Two-way optical time transfer (TWTT) links combined with one-way analysis.

This configuration maximizes sensitivity to the disformal coupling $B(\phi)$. Evaluating Paper 0's converged reduced-connection diagnostic (Appendix E, R6) directly on this 20,000 km MEO geometry yields a single-orientation circulation $|H_{\circlearrowright}| = 9.16\times 10^{-14}$ s ($1{,}000$ km arc), $3.64\times 10^{-13}$ s ($2{,}000$ km arc), and $8.08\times 10^{-13}$ s ($3{,}000$ km arc), corresponding under the direction-reversed difference estimator $H_{\rm resid} = H_{\circlearrowright} - H_{\circlearrowleft} = 2 H_{\circlearrowright}$ to $|H_{\rm resid}| = 1.83\times 10^{-13}$ s, $7.27\times 10^{-13}$ s, and $1.62\times 10^{-12}$ s ($6.69\times 10^{-13}$, $2.58\times 10^{-12}$, and $5.57\times 10^{-12}$ fractional over $T_{\rm loop} = 0.274\text{–}0.290$ s) at the conditional reduced normalization $B_0^{\rm R6} = +1$ (compared with $|H_{\circlearrowright}| = 4.33\times 10^{-13}$ s / $|H_{\rm resid}| = 8.66\times 10^{-13}$ s on Paper 0's 2,000 km / $60^\circ$ reference geometry). The R6 curve is a conditional reduced-connection sensitivity benchmark; by contrast, Paper 0's direct $Z(\xi)^{-1}$-dressed two-branch evaluation (Appendix E, R22) using the Gauss-flux gradient with a conditional local depth-proxy envelope gives $|H_{\circlearrowright}| = 5.66\times 10^{-21}$, $2.23\times 10^{-20}$, and $4.90\times 10^{-20}$ s and direction-reversed $|H_{\rm resid}| = 1.13\times 10^{-20}$, $4.46\times 10^{-20}$, and $9.80\times 10^{-20}$ s ($0.011$, $0.045$, and $0.098$ as; $4.13\times 10^{-20}$, $1.58\times 10^{-19}$, and $3.38\times 10^{-19}$ fractional) across the same 1,000, 2,000, and 3,000 km MEO triangles at $B_0 = +1$ (while the $Z(\xi)^{-1}$ factor remains a specific kinetically dressed EFT benchmark pending classical metric-level matching). Crucially, even if $B_0 = 0$ ($B_{\rm eff}\equiv 0$), Paper 0's canonical $\sigma = 1$ reciprocal metric already supplies a zero-free-parameter kinematic-reciprocal holonomy floor $H_{\rm resid}^{(B=0)}(C) = -(4\gamma_w^2/c^2)\oint_C u_\oplus(\mathbf x)(\mathbf w(t)\cdot d\mathbf x)$ from Earth's Planck-measured CMB velocity $w_{\rm CMB} = 369.82\ {\rm km\,s^{-1}}$ across Earth's Gauss-flux two-branch gradient, yielding direction-reversed $|H_{\rm resid}^{(B=0)}| = 5.08\times 10^{-21}$, $1.01\times 10^{-20}$, and $1.51\times 10^{-20}$ s ($0.0051$, $0.0101$, and $0.0151$ as; rising to $3.17\times 10^{-20}$ s at $60^\circ$, vs $3.83\times 10^{-21}$ s on the 2,000 km / $60^\circ$ reference loop) locked to the $23\ {\rm h}\ 56\ {\rm m}\ 04.09\ {\rm s}$ sidereal CMB-dipole phase — cleanly separable in Fourier space from the solar-diurnal $B_0$ derivative-disformal channel.

#### Numerical Predictions for MEO Configuration

For the proposed ground–MEO triangle (20,000 km satellite altitude, 1,000–3,000 km ground surface arc; exact six-link round-circuit duration $T_{\rm loop} = 0.274\text{–}0.290$ s for both directions in $H_{\rm raw}$, computed in `results/meo_holonomy_benchmarks.json`):

| Parameter | Value | Derivation |
|---|---|---|
| Loop time $T_{\rm loop}$ (six links) | 0.274–0.290 s | Exact six-link path length 82,103–86,922 km (single-orientation loop 41,052–43,461 km, 0.137–0.145 s; slant legs 20,026–20,230 km) |
| Sagnac contribution | Order 10–100 ns | Large enclosed area; dominant background (configuration-dependent) |
| Residual holonomy $\vert H_{\rm resid}\vert $ ($H_{\circlearrowright} - H_{\circlearrowleft}$) | Canonical $\sigma = 1$ sidereal floor at $B_{\rm eff} = 0$: $0.0051\text{–}0.0151$ as ($5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s; $3.83\times 10^{-21}$ s on 2,000 km / $60^\circ$ reference loop); orthogonal solar-diurnal $Z$-dressed $B_0 = +1$: $0.011\text{–}0.098$ as on 20,000 km MEO ($1.13\times 10^{-20}\text{–}9.80\times 10^{-20}$ s, $4.13\times 10^{-20}\text{–}3.38\times 10^{-19}$ fractional; $0.025$ as / $2.54\times 10^{-20}$ s on 2,000 km / $60^\circ$ reference loop; algebraic-depth-proxy MEO diagnostic $0.032\text{–}0.279$ as / $1.18\times 10^{-19}\text{–}9.63\times 10^{-19}$ fractional; $3.39\text{–}29.9$ as undressed Cassini-capped R6; $1.83\times 10^{5}\text{–}1.62\times 10^{6}$ as unscreened R6 reference) | Paper 0 direct $Z(\xi)^{-1}$-dressed two-branch evaluation with Gauss-flux gradient with a local depth-proxy envelope ($B_0 = +1$ admissible, $Z(\xi) = 1 + k\sqrt{\xi} + 2\xi$) vs conditional R6 reduced-connection reference on 20,000 km MEO |
| Required clock stability | $10^{-18}$ | State-of-the-art optical lattice clocks |
| Detection threshold | Order $10^{2}$ as | Single-loop absolute threshold set by subtraction residuals and link non-reciprocity (configuration-dependent) |
| Undressed null reach on $B_0$ | $B_0 \le 6.19\times 10^{-5}$ (3,000 km arc); $1.38\times 10^{-4}$ and $5.46\times 10^{-4}$ (2,000 and 1,000 km arcs) | A 100 as null on the direction-reversed estimator bounds the undressed reduced normalization at $10^{-16}\ {\rm s}/\vert H_{\rm resid}\vert $ — within a factor of four of the Cassini ceiling $B_0 \le 1.85\times 10^{-5}$ from a single terrestrial loop |

Feasibility status: While an unscreened reduced-connection benchmark at $B_0 = +1$ ($1.83\times 10^{5}$ to $1.62\times 10^{6}$ as) would exceed single-loop $\sim 10^2$ as Sagnac subtraction residuals, Paper 0's kinetically dressed disformal benchmark ($Z(\xi) = 1 + k\sqrt{\xi} + 2\xi$, keeping canonical $B_0 = +1$ Cassini- and GW170817-safe) places the Gauss-flux-gradient 20,000 km MEO benchmark at $0.011\text{–}0.098$ as ($4.13\times 10^{-20}$ to $3.38\times 10^{-19}$ fractional; $0.025$ as / $2.54\times 10^{-20}$ s on the 2,000 km reference loop; algebraic-depth-proxy diagnostic $0.032\text{–}0.279$ as on MEO and $0.073$ as on the reference loop; $\le 3.39\text{–}29.9$ as under the undressed Cassini ceiling). Because the 1,000–2,000 km arcs lie below and the 3,000 km arc sits near Paper 0's $\sim 8\times 10^{-19}$ RSS systematic floor, direction-reversed $\mathrm{CW} - \mathrm{CCW}$ counter-propagating loop differencing, multi-triangle differential geometry, and an explicit moving-link dynamic Sagnac/aberration residual model over the $0.274\text{–}0.290$ s six-link transit are mandatory before claiming detection reach at $B_0 = +1$.

##### 8.2.4 Explicit Error Budget

The experimental design relies on precise modeling to isolate the TEP residual. The Sagnac effect poses the most significant challenge:

#### Sagnac Modeling and Subtraction

| Source | Contribution | Uncertainty | Subtraction Method |
|---|---|---|---|
| Earth rotation (IERS) | ~100 ns | Order $10^{2}$ as (after modeling) | Precise ephemerides + IERS EOP |
| Polar motion | 0.5 ns | Order $10^2\text{–}10^3$ as (after modeling) | IERS polar motion parameters |
| Geodetic effects | 0.1 ns | Order $10^2\text{–}10^3$ as (after modeling) | ITRF reference frame |
| Clock drift & instability | 0.1–0.5 as | ~0.1 as | Continuous optical lattice frequency tracking ($10^{-18}$ stability) |
| TEP signal (direction-reversed $H_{\rm resid}$) | $0.011\text{–}0.098$ as on 20,000 km MEO at $Z$-dressed $B_0 = +1$ ($0.025$ as on 2,000 km reference loop; algebraic-depth-proxy diagnostic $0.032\text{–}0.279$ as MEO / $0.073$ as reference; $3.39\text{–}29.9$ as undressed Cassini ceiling; $1.83\times 10^{5}\text{–}1.62\times 10^{6}$ as unscreened R6 reference) | Kinetically dressed disformal benchmark (Paper 0 R22) | Direction-reversed $\mathrm{CW} - \mathrm{CCW}$ loop differencing + differential multi-triangle geometry + moving-link dynamic Sagnac/aberration model required |

Challenge: Absolute Sagnac subtraction is ultimately limited by geodetic and dynamical modeling (satellite orbits, Earth rotation, and link calibration). Detecting sub-femtosecond residuals therefore requires differential strategies (comparing loops with different field-gradient sensitivities but similar Sagnac projections) rather than relying solely on absolute subtraction. Feasibility depends on achieving the required link precision and systematic control.

##### 8.2.5 Multiple Geometries for Cross-Validation

To further distinguish TEP from Sagnac effects, use multiple triangle configurations:

**Validation:**

#### Geometry Discrimination Strategy

- Large-area triangle: Maximizes TEP signal (flux of time-transport curvature).

- Variable-area comparison: Signal should scale with loop area (unlike clock systematics).

- Opposite-orientation triangles: Sagnac changes sign; TEP holonomy sign depends on field gradient topology.

- Altitude variation: TEP depends on vertical field gradients ($\nabla\phi$); Sagnac depends only on rotation axis projection.

Consistency across geometries provides robust discrimination between residual holonomy $H_{\rm resid}$ and Sagnac rotation effects.

##### 8.2.6 Technical Requirements

| Parameter | Requirement | Current Technology |
|---|---|---|
| Clock stability | 10⁻¹⁸ over measurement period | Achievable with optical lattice clocks |
| One-way link precision | Femtosecond (averaging to as) | Optical links + carrier phase analysis |
| Baseline length | Large Area (MEO loop) | Ground-Satellite-Ground configuration |
| Atmospheric correction | Must not assume GR propagation | Requires independent calibration |

##### 8.2.7 The Critical Innovation

The key requirement is genuinely one-way links. Current time transfer methods (two-way satellite time transfer, GPS common-view) use round-trip or common-mode techniques that cancel holonomy by construction.

One-way optical links between ground stations and satellites (or between satellites) could provide the required configuration. The European Space Agency's ACES mission includes a one-way link capability that could, in principle, be used for holonomy measurements—though this is not part of the planned science program.

##### 8.2.8 Objections and Replies

**Critical Analysis:**

#### Common Objections

- Objection: One-way times are convention-dependent; the observable is not physical.

- Objection: Any loop timing signal is just the Sagnac effect (Earth rotation).

- Objection: Atmospheric and link delays dominate the femtosecond/attosecond signal.

- Objection: Subtracting $H_{GR}$ assumes GR and makes the test circular.

#### Replies (Operational and Falsifiable)

- Reply: The loop observable $H_{raw}$ is constructed from recorded emission time tags and reception clock readouts; constant clock offsets cancel exactly in the direction-reversed loop difference.

- Reply: Sagnac contributions are geometry-controlled. Using precise IERS Earth-orientation parameters and satellite ephemerides, the modeled Sagnac term can be subtracted to the level set by geodetic uncertainty. The key discriminator is a residual with the predicted geometry dependence, testable across multiple loop configurations.

- Reply: Link systematics are handled by two-way optical time transfer (TWTT) for synchronization and one-way analysis, plus dual-frequency links. The signal scales with loop area (flux), while many systematics scale with path length or are geometry-independent.

- Reply: $H_{GR}$ subtraction is treated as a modeled calibration. The discriminator is whether a *residual* remains that scales with field gradients (TEP) rather than rotation (Sagnac).

##### 8.2.9 Formal Note: Why Isotropic-Conformal Models Give $H_{\rm resid} = 0$ While Canonical $\sigma = 1$ Does Not

#### Exactness, Reciprocity, and Residual Holonomy

In the theory formulation, time transport along a link can be represented by an effective one-form Ω. In the isotropic-conformal shorthand ($\sigma = -1$, $\tilde g_{\mu\nu} = A^2 g_{\mu\nu}$, $B = 0$)—or in a frame comoving with $U_\mu$—Ω reduces to an exact gradient term, Ω ∝ d(ln A)/2, whose curl vanishes. After subtracting modeled GR loop effects (Sagnac, Shapiro, gravito-magnetic terms), the residual loop integral therefore satisfies $H_{\rm resid} = \oint\Omega = 0$ on simply connected domains. On Paper 0's canonical $\sigma = 1$ reciprocal metric, however, the longitudinal foliation piece $(A_{\rm loc}^{-2}A_{\rm sp}^2 - A_{\rm loc}^2)U_\mu U_\nu$ breaks exactness for any observer moving with velocity $\mathbf{v}_\oplus$ relative to $U_\mu$, yielding a zero-parameter sidereal-locked floor $|H_{\rm resid}(B_{\rm eff}=0)| = 3.83 \times 10^{-21}$ s on the 2,000 km reference loop ($5.08 \times 10^{-21}\text{–}1.51 \times 10^{-20}$ s on MEO triangles). Transverse derivative-disformal coupling $B_{\rm eff} \neq 0$ then adds an independent, solar-gradient-locked diurnal circulation channel.

Throughout the paper, references to $H_{\rm resid}$ as a discriminator should therefore be understood as probing both the canonical $\sigma = 1$ kinematic-reciprocal sidereal floor (present even at $B_{\rm eff} = 0$) and the orthogonal solar-diurnal derivative-disformal sector ($B_{\rm eff} \neq 0$), whereas only the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or a comoving frame yields $H_{\rm resid} = 0$ identically.

##### 8.2.10 The $B_{\rm eff} = 0$ Limit and TEP Testability

A natural question is what remains testable if the transverse derivative-disformal coupling vanishes ($B_{\rm eff} = 0$), or in the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) where $H_{\rm resid} = 0$ identically to GR.

**Critical Analysis:**

#### Resolution: Dual-Channel Holonomy and Multi-Signature Discrimination

On Paper 0's canonical $\sigma = 1$ reciprocal metric, even $B_{\rm eff} = 0$ retains a non-vanishing, zero-parameter sidereal holonomy floor ($5.08 \times 10^{-21}\text{–}1.51 \times 10^{-20}$ s on MEO triangles; §8.2.3), while $B_{\rm eff} \neq 0$ adds an orthogonal solar-diurnal disformal signal. Even in the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) where $H_{\rm resid} = 0$, TEP remains testable through complementary conformal-sector clock-network observables via A(φ):

The following signatures are currently best viewed as hypotheses motivated by preliminary analyses rather than established empirical facts:

- GNSS Distance Correlations: Exponential-like distance structure in clock residual correlations on continental-to-global baselines (order $10^3\text{–}10^4$ km) has been reported in GNSS clock products. This claim requires independent replication using raw data and explicit systematic controls.

- Orbital Velocity Coupling: A correlation between GNSS-derived metrics and Earth's orbital dynamics has been reported. Establishing whether this reflects physics or analysis artifacts requires independent replication with pre-specified endpoints and null tests.

- Annual-Phase Direction: GNSS clock analyses recover a direction near Earth's aphelion velocity tangent, while the directed CMB-apex template is anti-phase and the Solar Apex is null. Independent, blinded replication should test this signed annual phase rather than undirected proximity to the CMB axis.

- Multi-Constellation Consistency: If the signal is physical (conformal coupling to matter), it must be present across GPS, GLONASS, Galileo, and BeiDou with the same covariance morphology, while product- and estimator-dependent scale variation is expected (Paper 14). Systematic artifacts would instead show constellation-dependent structure.

The triangle holonomy test probes two orthogonal channels on Paper 0's canonical $\sigma = 1$ metric: the zero-parameter sidereal kinematic-reciprocal floor present even at $B_{\rm eff} = 0$ ($0.0051\text{–}0.0151$ as on MEO triangles), and the solar-diurnal derivative-disformal coupling $B_{\rm eff}(\phi, X) \neq 0$ ($0.011\text{–}0.098$ as at $Z$-dressed $B_0 = +1$). GW170817 bounds the fractional GW–EM speed difference $|c_g - c_\gamma|/c$ at the $\text{few} \times 10^{-15}$ level under standard emission-time assumptions, strongly constraining disformal cone tilts in many scalar-tensor models (e.g., Ezquiaga & Zumalacárregui 2017). Clock-sector disformal coupling remains detectable at the attosecond-level residuals targeted in the table in §8.2.3. These residual levels should be regarded as indicative feasibility thresholds rather than finalized performance specifications.

#### Testability Hierarchy

| TEP Sector | Coupling Type | Primary Test | Status |
|---|---|---|---|
| Conformal & $\sigma = 1$ Reciprocal ($B_{\rm eff} = 0$) | $A_{\rm loc}, A_{\rm sp}$ clock rates & longitudinal foliation | GNSS correlations, orbital coupling, preferred-axis recovery, and sidereal $B_{\rm eff} = 0$ triangle holonomy floor ($3.83\times 10^{-21}$ s ref; $5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s MEO) | GNSS signatures exploratory; sidereal optical loop untested |
| Transverse Disformal ($B_{\rm eff} \neq 0$) | $B_{\rm eff}(\phi, X)$ propagation | Solar-diurnal triangle holonomy ($1.13\times 10^{-20}\text{–}9.80\times 10^{-20}$ s MEO), GW speed | GW sector constrained; clock sector untested |

Bottom line: TEP is falsifiable even at $B_{\rm eff} = 0$. On the canonical $\sigma = 1$ metric, $B_{\rm eff} = 0$ retains both the conformal clock-network predictions and the zero-parameter sidereal holonomy floor, while $B_{\rm eff} \neq 0$ adds an orthogonal solar-diurnal holonomy channel; only the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or a comoving frame yields $H_{\rm resid} = 0$ identically.

### 8.3 Interplanetary Closed-Loop Timing

Deep space baselines are attractive for probing disformal structure because they accumulate propagation effects over long paths. However, a two-point one-way asymmetry is not, by itself, an operational observable because it depends on unknown clock offsets and drifts between endpoints. An interplanetary discriminator therefore requires an explicitly offset-invariant, direction-reversing closed-loop construction.

##### 8.3.1 The Observable: AU-Scale Loop Holonomy

#### Estimator

Consider three nodes, such as an Earth station A and two spacecraft B and C. Each link is a one-way, time-tagged optical transfer giving $\Delta_{ij} = \tau_j^r - \tau_i^e$.

The raw AU-scale loop holonomy is defined by the direction-reversed loop difference:

$$H_{\rm AU,raw} \equiv (\Delta_{AB} + \Delta_{BC} + \Delta_{CA}) - (\Delta_{AC} + \Delta_{CB} + \Delta_{BA}).$$

**Critical Analysis:**

#### Operational Invariance

Constant clock offsets cancel algebraically in $H_{\rm AU,raw}$ by the same mechanism as in the terrestrial triangle test. The observable is therefore well-defined without assuming an external synchronization convention, provided that emission and reception time tags are recorded for each one-way link.

##### 8.3.2 Physical Content

The signal of interest is the GR-subtracted residual holonomy $H_{\rm AU,resid} = H_{\rm AU,raw} - H_{\rm AU,GR}$. The modeled GR term includes Shapiro delay contributions from solar-system bodies, kinematic loop terms from platform motion, and plasma dispersion. A nonzero residual with the predicted geometry dependence would indicate non-exact time transport beyond the modeled GR loop effects.

##### 8.3.3 Proposed Configuration

- Three-node geometry using one Earth terminal and two spacecraft (or one spacecraft plus a second Earth terminal), enabling both loop orientations.

- Optical time transfer with recorded emission and reception time tags for each directed link.

- Dual-frequency calibration (or independent plasma monitoring) to control dispersive delays.

- End-to-end modeling of ephemerides and Shapiro delays to construct $H_{\rm AU,GR}$.

##### 8.3.4 Forecast and Feasibility

#### Interplanetary Forecast

| Parameter | Target Value | Physical Implication |
|---|---|---|
| Baseline | 0.5–2 AU | Long integration path and large loop geometry |
| Loop time scale | $T_{\text{loop}} \sim 10^3$ s | Six one-way links contribute to $H_{\rm AU,raw}$ |
| Residual target | $H_{\rm AU,resid} \sim 0.1$–10 ps (indicative) | AU-scale analogue of the triangle-holonomy discriminator; feasibility depends on plasma and ephemeris calibration |

This test is technologically demanding because it couples precision time transfer to deep-space navigation and plasma calibration. Its primary value is conceptual: it upgrades interplanetary timing from a convention-dependent two-node asymmetry to an offset-invariant, closed-loop observable.

### 8.4 GNSS Correlation Replication

Exploratory analyses within the TEP research program have suggested distance-structured correlations in GNSS clock data with correlation length on the order of $10^3\text{–}10^4$ km. Independent, blinded replication of this analysis would provide strong evidence for or against the TEP interpretation.

##### 8.4.1 The Existing Evidence

Exploratory analysis from the TEP research program, using 25 years of CODE clock products and cross-validated with IGS and ESA analysis centers, suggests:

- Exponential decay of clock correlations with distance

- Correlation length of order a $\text{few} \times 10^3$ km (reported example: λ ≈ $\text{few} \times 10^3$ km under one estimator)

- Consistency across three independent analysis centers (R² = 0.92–0.97)

- Orbital-dynamics coupling (reported correlation with Earth's orbital velocity)

- An annual-phase direction near Earth's aphelion velocity tangent, with the CMB apex anti-phase

Status: These findings constitute preliminary evidence requiring independent replication. This paper treats them as a motivating hypothesis and does not assume their numerical values when specifying the discriminating measurement geometries.

##### 8.4.2 The Reproducibility Mandate

For these claims to be scientifically accepted, future analysis must move beyond preliminary reports to a fully transparent reproducibility package. Any confirming study must provide:

#### Required Reproducibility Standards

- Exact Datasets: Specification of precise products (e.g., IGS `clk` 30s vs 5m), specific stations (IGS site IDs), and exact time windows used.

- Preprocessing Pipeline: Full code or algorithmic description of outlier removal, reference clock definition, and detrending methods (linear vs polynomial).

- Null Simulations: Injection/recovery tests where synthetic TEP signals are added to noise to verify detection efficiency, and "scrambled" null tests (randomizing station locations) to verify zero signal.

- Multiple-Testing Corrections: Statistical penalties for searching across multiple correlation lengths ($\lambda$) and lag times.

Without these controls, exponential fits to noisy residuals can be spurious. The TEP program commits to releasing a public codebase (TEP-GNSS-Open) meeting these standards.

##### 8.4.3 Replication Requirements

Independent replication should:

- Use raw GNSS data (not processed clock products) to avoid filtering artifacts

- Apply minimal processing to preserve spatial correlations

- Test multiple constellations (GPS, GLONASS, Galileo, BeiDou)

- Verify the correlation length is consistent across datasets

- Test for systematic artifacts (ionospheric, tropospheric, orbital)

##### 8.4.4 Falsification Criteria

The TEP interpretation would be falsified if:

- Correlation length falls outside 500-20,000 km range

- Correlations disappear in raw data under independent minimal processing

- Correlations are explained by known systematic effects

- Different constellations show inconsistent correlation lengths

- In the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$), TEP is not falsified by null holonomy alone and requires independent disconfirmation via clock-correlation or distance-structured observables; on canonical $\sigma = 1$, a null loop bound below the $5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s sidereal floor directly constrains the reciprocal foliation sector

### 8.5 Optical Clock Networks and Environmental Screening

The next generation of optical clock networks—connected by optical fiber or free-space links—could provide unprecedented sensitivity to synchronization structure and environmental screening mechanisms.

##### 8.5.1 Current Developments

Several projects are developing continental-scale optical clock networks:

- European fiber network connecting national metrology institutes

- NIST-JILA optical link in Boulder, Colorado

- Proposed intercontinental optical links

##### 8.5.2 TEP Sensitivity: Two Distinct Roles

Role I: Open-Path Conformal Mapping (Distance Correlations and Environmental Screening). As established in Section 3.1.3, active two-way fiber noise cancellation removes propagation-path noise without cancelling endpoint proper-frequency differences $\nu_2/\nu_1 = A(\phi_2)/A(\phi_1)$. Continental fiber links (including open $b_1 = 0$ star-tree topologies such as the European NPL–SYRTE–PTB–INRIM network analyzed in Paper 33 Step 181) directly test the conformal-sector spatial covariance at the $\delta\tau/\tau \sim 10^{-18}$ level over 700–1,000 km baselines, while deploying transportable clocks across altitude/density steps (sea level vs. mountain vs. LEO) maps the environmental screening profile $\phi(x)$ where ambient acceleration crosses $g_t/G$.

Role II: Closed-Loop Synchronization Holonomy ($b_1 \ge 1$). Testing non-exact synchronization transport (both the canonical $\sigma = 1$ sidereal floor at $B_{\rm eff} = 0$ and the orthogonal solar-diurnal disformal signal at $B_{\rm eff} \neq 0$) requires closing the network topology into a physical loop with directional one-way links so that $\oint_C \tilde{\sigma}$ does not vanish identically by tree topology ($b_1 = 0$).

##### 8.5.3 Critical Design Considerations

To test both sectors cleanly, optical clock networks must:

- Separate open-path frequency-ratio campaigns (probing conformal spatial covariance and altitude screening with pre-registered clock-systematic controls) from closed-loop ($b_1 \ge 1$) one-way circuits (probing dual-channel reciprocal and disformal holonomy)

- Span continental-to-global baselines (order $10^3\text{–}10^4$ km)

- Operate continuously with simultaneous common-epoch comparison across multiple co-located and remote clock pairs

- Deploy transportable clocks to varying environments (density/altitude) to map screening directly

### 8.6 Matter-Wave Interferometry

Atom interferometers provide a complementary probe sensitive to the gradients of the conformal factor $\nabla \ln A(\phi)$.

- Objective: Measure $\nabla\nabla \ln A(\phi)$ via differential phases in atom interferometers.

- Design: Long-baseline or tall fountain interferometers (Sr, Rb) in gradiometric configurations.

- Discrimination: Combine with mechanical gravimeters. GR affects both; TEP scalar gradients affect atoms (via $A(\phi)$) differently from bulk mass (if composition-dependent couplings exist, though A is universal at leading order).

### 8.7 Explicit TEP Predictions

To ensure falsifiability, TEP makes specific numerical predictions for each proposed test. These predictions are derived from the theoretical framework (Paper 0). Numerical ranges are order-of-magnitude targets; where they are informed by reported GNSS analyses, they are treated as provisional pending independent replication.

#### Quantitative TEP Predictions

| Observable | TEP Prediction | Derivation | Falsification Criterion |
|---|---|---|---|
| Correlation length λ | 1,000–10,000 km | Temporal Topology transition radius $R_T(M_\oplus) \approx 4{,}150$ km ($\rho_T \approx 20\text{ g/cm}^3$) and empirical GNSS span ($1{,}050$–$4{,}350$ km) | < 500 km or > 20,000 km (excludes empirical cross-network consistency) |
| Residual holonomy $\vert H_{\rm resid}\vert $ ($H_{\circlearrowright} - H_{\circlearrowleft}$) | Canonical $\sigma = 1$ sidereal floor at $B_{\rm eff} = 0$: $5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s ($0.0051\text{–}0.0151$ as; $3.83\times 10^{-21}$ s on 2,000 km reference loop); orthogonal solar-diurnal $Z$-dressed $B_0 = +1$: $1.13\times 10^{-20}\text{–}9.80\times 10^{-20}$ s ($0.011\text{–}0.098$ as, $4.13\times 10^{-20}\text{–}3.38\times 10^{-19}$ fractional) on 20,000 km MEO ($2.54\times 10^{-20}$ s / $0.025$ as on 2,000 km reference loop; algebraic-depth-proxy diagnostic $7.32\times 10^{-20}$ s; $\le 3.39\text{–}29.9$ as undressed Cassini-capped MEO; $1.83\times 10^{5}\text{–}1.62\times 10^{6}$ as unscreened R6 reference) | Paper 0 canonical $\sigma = 1$ reciprocal foliation ($B_{\rm eff} = 0$ sidereal floor via Earth's $369.82\ {\rm km\,s^{-1}}$ motion relative to $U_\mu$) plus kinetically dressed disformal EFT benchmark ($Z(\xi) = 1 + k\sqrt{\xi} + 2\xi$, $B_0 = +1$ admissible, Gauss-flux gradient with a local depth-proxy envelope); direction-reversed $\mathrm{CW} - \mathrm{CCW}$ loop difference flips sign under orientation reversal, with the solar-diurnal disformal term vanishing at $B_0 = 0$ while the sidereal $\sigma = 1$ floor persists | Direction-reversed $\mathrm{CW} - \mathrm{CCW}$ optical loop null at $10^{-18}\text{–}10^{-20}$ fractional ($\vert H_{\rm resid}\vert /T_{\rm loop}$), combined with a moving-link dynamic Sagnac/aberration model, tests both canonical $B_0 = \mathcal{O}(1)$ kinetic dressing and the $B_{\rm eff} = 0$ sidereal floor without violating Cassini or GW170817 |
| Interplanetary Closed-Loop Residual | 0.1–10 ps (AU-scale loop) | Direction-reversed loop: $H_{\rm AU,resid} = H_{\rm AU,raw} - H_{\rm AU,GR}$ | $\vert H_{\rm AU,resid}\vert  < 0.01\text{ ps}$ after GR subtraction |
| EW/NS anisotropy (Paper 2 network) | Spherical-horizon ensemble prediction 2.02; observed pooled ratio 2.16 | Fixed station geometry and a matched estimator; separate tests for distance and time dependence | Compare with dependence-aware uncertainty in the same geometry |
| Orbital coupling | \|r\| > 0.5 with orbital velocity | Phenomenological hypothesis: velocity-modulated screening boundary; pending dynamical derivation | \|r\| < 0.3 or wrong phase |
| Preferred-direction recovery | signed annual phase near aphelion velocity tangent; CMB apex anti-phase | Phenomenological hypothesis: preferred-axis structure along the cosmological drift gradient; pending full inhomogeneous solution | axis > 60° separation |

#### Phenomenological Benchmark

Some phenomenological discussions adopt a working benchmark correlation length on the order of $10^3\text{–}10^4$ km (as reported in GNSS analyses) to illustrate experimental sensitivity and to parameterize a representative screening scale. This manuscript does not rely on that benchmark: the underdetermination and the proposed discriminating observables are defined independently of any particular GNSS-derived parameter value.

Independent replication remains essential. If replication fails to confirm a robust distance-structured correlation in raw GNSS observables, any GNSS-informed parameter inference (including mapping an effective correlation length to a field mass scale) would require revision.

### 8.8 Summary: The Experimental Frontier

The five experimental classes quantified in Section 8.7 — direction-reversed MEO triangle holonomy ($H_{\rm resid}$, probing both the canonical $\sigma = 1$ sidereal floor at $B_{\rm eff} = 0$ and the solar-diurnal $Z$-dressed $B_0 = +1$ disformal channel), AU-scale interplanetary closed-loop timing, raw-data GNSS covariance replication, continental one-way optical-clock networks, and matter-wave gradiometry paired with mechanical gravimeters — share one structural feature: each breaks the two-way or local single-path symmetry that characterizes the existing relativistic test canon. By isolating closed-loop residual holonomy $H_{\rm resid}$ or multi-station one-way clock covariance, they directly access the synchronization and conformal-gradient sectors where GR predicts exact nulls ($H_{\rm resid} = 0$, zero non-gravitational spatial clock structure) while TEP predicts non-vanishing, orientation-odd or distance-structured signatures.

None of these measurements has yet been executed as a dedicated test of global synchronization integrability. The experimental frontier therefore lies not merely in tightening precision inside two-way or local equivalence configurations, but in deploying asymmetric loop and network geometries specifically sensitive to the matter-metric transport connection.

## 9. Discussion: The Underdetermination Problem

The analysis presented in Sections 3-7 reveals a systematic pattern: precision tests of general relativity constrain parameters within an assumed framework rather than discriminating between frameworks. This section examines the philosophical implications and situates the findings within the broader context of theory testing in physics.

### 9.1 The Duhem-Quine Thesis in Relativistic Metrology

The Duhem-Quine thesis holds that scientific hypotheses cannot be tested in isolation; any test involves auxiliary assumptions that could be revised instead of the primary hypothesis. This thesis finds stark expression in precision tests of GR.

##### 9.1.1 Theory-Laden Observation

Every precision measurement requires corrections for systematic effects. These corrections are derived from theoretical models:

- Tropospheric delay corrections rely on refractivity models combined with a relativistic signal-path geometry

- Solar plasma corrections rely on electron-density models combined with spacecraft ephemerides and tracking geometry

- Orbital dynamics are expressed in relativistic reference systems and ephemerides

- Clock comparisons adopt a coordinate-time standard within an assumed relativistic reference frame

The framework being tested generates the corrections applied to test it. This is standard practice in precision metrology: systematic corrections require theoretical and empirical auxiliary models; the logical point is that the "test" is conditional on those auxiliaries. "Testing GR" is therefore more accurately described as "testing the self-consistency of a GR-anchored data-reduction pipeline within a specified model class."

##### 9.1.2 The Auxiliary Hypothesis Problem

When a measurement agrees with GR, the conclusion is: "GR is confirmed." When a measurement disagrees, the response is typically to revise auxiliary assumptions (calibration errors, unmodeled systematics) rather than question GR.

This asymmetry is rational—GR has enormous empirical support—but it illustrates how discrepancies are often underdetermined between core theory and auxiliary models unless experiments are designed to vary the auxiliaries independently.

### 9.2 The Conventionality of Simultaneity

The philosophical literature on the conventionality of simultaneity, initiated by Reichenbach and developed by Grünbaum, Salmon, and others, directly addresses the issues raised in this paper. This section translates these philosophical insights into operational terms accessible to experimental physicists.

##### 9.2.1 The Operational Problem: Measuring with the Thing You're Measuring

#### The Core Issue in Plain Language

You cannot define synchronization using light rays if the speed of light is the thing you are trying to measure.

Einstein's synchronization procedure uses light signals to define "simultaneous." But this procedure assumes light travels at the same speed in both directions. To verify this assumption, you would need to measure one-way light speed—which requires synchronized clocks. The reasoning is circular.

##### 9.2.2 The Rubber Ruler Analogy

#### Why Two Metrics Are Necessary

Imagine you have a rubber ruler that can stretch. You want to measure whether the ruler is stretching. But the only measuring device you have is... the ruler itself.

- If the ruler stretches uniformly, every measurement you make with it will still give the same numbers

- You cannot detect the stretching using only the stretching ruler

- To detect stretching, you need a *second, independent reference*—a rigid ruler that doesn't stretch

In GR, spacetime is the only ruler. If spacetime "stretches" (the metric changes), all measurements made with spacetime—including light propagation—stretch with it. You cannot detect the change.

##### 9.2.3 Reichenbach's ε-Synchronization

Reichenbach formalized this insight mathematically. Einstein's synchronization convention (ε = 1/2, meaning light takes equal time in each direction) is not empirically determined. Any value 0 < ε < 1 yields an empirically equivalent theory.

The one-way speed of light is:

$$c_+ = \frac{c}{2\varepsilon} \quad \text{(forward direction)}$$
$$c_- = \frac{c}{2(1-\varepsilon)} \quad \text{(backward direction)}$$

Only the round-trip speed c is empirically determined. The choice ε = 1/2 is conventional, not empirical—unless you have an independent way to synchronize clocks.

##### 9.2.4 Malament's Theorem: The Uniqueness Claim

Malament (1977) proved that Einstein synchronization is the unique synchronization definable from the causal structure of Minkowski spacetime. This is often cited as resolving the conventionality debate in favor of ε = 1/2.

**Critical Analysis:**

#### What Malament's Theorem Actually Says

In operational terms: *If light rays are your only tool for defining simultaneity, then Einstein synchronization is the only consistent choice.*

This is true—but it assumes light rays are your only tool. The theorem's premise is that the causal structure (determined by light propagation) is the fundamental structure of spacetime.

#### Why It Doesn't Apply to TEP

TEP has two geometric structures, $g_{\mu\nu}$ and $\tilde g_{\mu\nu}$, but all nongravitational matter, clocks, and photons couple to the same matter metric $\tilde g_{\mu\nu}$. The discriminator is not a disagreement between a “clock metric” and a “light metric.” It is a GR-subtracted non-exact synchronization structure in the matter geometry,

$$H_{\rm resid}=\oint_C(\tilde\sigma-\sigma_{\rm GR}).$$

#### The Key Point: Malament Assumes Global Integrability

In standard single-metric general relativity, the light-cone structure uniquely determines the conformal causal geometry, and Malament's theorem establishes that Einstein standard synchronization is the unique non-trivial equivalence relation definable from that causal order. Crucially, Malament's theorem takes for granted that the synchronization connection is integrable—that is, exact across the manifold ($\oint \sigma = 0$). In TEP, while all matter and light share the identical matter metric $\tilde g_{\mu\nu}$ (preserving local Lorentz invariance and causal light cones), dynamical time allows for non-exact synchronization transport. When non-exact or disformal terms are present, closed-loop transport develops a non-zero residual holonomy $H_{\rm resid} \neq 0$. Malament's theorem does not rule out such structures because it presupposes an integrable, path-independent simultaneity slice.

##### 9.2.5 The Two-Clock Thought Experiment

#### Making It Concrete

Imagine two identical atomic clocks, A and B, separated by distance L. You want to synchronize them.

GR procedure:

- Send a light pulse from A to B

- B reflects it back to A

- A measures round-trip time T = 2L/c

- Conclude: one-way time is T/2 = L/c (by convention)

The hidden assumption: Light takes equal time in each direction. But you cannot verify this without already-synchronized clocks!

TEP alternative:

- The scalar field φ affects clock rates through A(φ)

- If φ differs at A and B, clocks tick at different rates

- Light still travels at invariant local speed $c$ in every freely falling laboratory (universal coupling to $\tilde g_{\mu\nu}$)

A conformal clock-rate difference can alter transported clock histories, but clocks and photons remain governed by the same matter metric $\tilde g_{\mu\nu}$. The independent observable is therefore not a disagreement between a clock metric and a light metric, but the GR-subtracted closed-loop residual $H_{\rm resid}=\oint_C(\tilde\sigma-\sigma_{\rm GR})$, which vanishes in the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or in a frame comoving with $U_\mu$, yet is nonzero on Paper 0's canonical $\sigma = 1$ reciprocal metric both through the zero-parameter kinematic-reciprocal sidereal floor at $B_{\rm eff} = 0$ and through the orthogonal solar-diurnal disformal contribution at $B_{\rm eff} \neq 0$.

##### 9.2.6 Implications for TEP

TEP is not a simple Reichenbach ε ≠ 1/2 anisotropic light-speed theory. This distinction is critical for understanding what TEP actually claims and how it differs from conventional alternatives to special relativity.

**Critical Analysis:**

#### What TEP Is NOT

- Not an ε ≠ 1/2 theory: TEP does not claim that light travels at different speeds in different directions within a single reference frame.

- Not a Lorentz violation: Local Lorentz invariance holds exactly in freely falling laboratories. The speed of light is isotropic locally (ε = 1/2 locally).

- Not a preferred-frame theory (in the local Lorentz-violating sense): While the cosmic synchrony foliation $\theta(x)$ defines a cosmological temporal gradient, every freely falling laboratory experiences exact Special Relativity with invariant local $c$ on tangent spaces of $\tilde g_{\mu\nu}$.

#### What TEP Actually Claims

TEP preserves local Lorentz invariance, including local isotropy of light propagation, while introducing two global observables: conformal-sector spatial clock-network covariance/open-path temporal transport, and disformal or otherwise non-exact closed-loop synchronization holonomy. The key distinction:

- Locally: Light propagates isotropically at c in all directions (ε = 1/2)

- Globally: different environments and transported histories can produce conformal clock-rate differences. While $\oint d\ln A=0$ in the isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or in a frame comoving with $U_\mu$ on a smooth simply connected region, Paper 0's canonical $\sigma = 1$ reciprocal metric produces a non-vanishing sidereal kinematic-reciprocal holonomy floor even at $B_{\rm eff} = 0$, supplemented by a solar-gradient-locked disformal circulation when $B_{\rm eff} \neq 0$.

- Operationally: Two-way measurements (which average forward and backward paths) see no anisotropy. One-way closed loops can reveal residual holonomy $H_{\rm resid}$ via both the canonical $\sigma = 1$ sidereal floor at $B_{\rm eff} = 0$ and the orthogonal solar-diurnal disformal channel at $B_{\rm eff} \neq 0$.

This is fundamentally different from Reichenbach's ε-synchronization, which modifies the *local* one-way speed of light within a single frame. TEP modifies *global* synchronization structure while preserving local isotropy.

#### The Bottom Line for Experimentalists

The triangle holonomy test targets $H_{\rm resid}=\oint_C(\tilde\sigma-\sigma_{\rm GR})$ directly. If the GR-subtracted residual is nonzero, synchronization is non-integrable in the matter geometry.

### 9.3 Underdetermination vs. Falsifiability

The underdetermination identified in this paper is not the radical underdetermination of Quine (where infinitely many theories fit any finite data). It is a specific, resolvable underdetermination: existing tests do not directly probe the observables that distinguish GR from TEP, but new tests could.

##### 9.3.1 The Structure of the Underdetermination

| Observable | GR Prediction | TEP Prediction | Status |
|---|---|---|---|
| Local clock rates | $d\tau/dt = \sqrt{-g_{00}}$ | $d\tau/dt = \sqrt{-\tilde{g}_{00}} = A_{\rm loc}\sqrt{-g_{00}} \approx \sqrt{-g_{00}}$ (screened) | Identical locally / in screened wells |
| Round-trip light time | 2L/c | 2L/c | Identical |
| PPN γ | 1 | 1 | Identical |
| $c_\gamma\text{ vs }c_g$ | Equal | Equal on shared $B_{\rm eff} = 0$ cone | Identical |
| Residual holonomy $H_{\rm resid}$ | 0 | 0 in isotropic-conformal shorthand ($\sigma = -1$, $B = 0$) or comoving with $U_\mu$; on canonical $\sigma = 1$, nonzero sidereal floor at $B_{\rm eff} = 0$ ($3.83\times 10^{-21}$ s ref; $5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s MEO) plus orthogonal solar-diurnal signal at $B_{\rm eff} \neq 0$ | Distinguishable |
| Clock correlations | None (or systematic) | Exponential decay | Distinguishable |

##### 9.3.2 Resolvable Underdetermination

The underdetermination is resolvable because GR and TEP make different predictions for observables that have not yet been measured with appropriate configurations. The triangle holonomy test, interplanetary closed-loop timing, and GNSS correlation replication could all distinguish the theories.

This is not a failure of falsifiability but a gap in the experimental program. The tests that would discriminate have simply not been performed.

### 9.4 The Sociology of Precision Tests

Why have discriminating tests not been performed? Several factors contribute:

##### 9.4.1 Two-Way Convenience

Two-way measurements are experimentally simpler. They require only one clock, avoid synchronization problems, and provide gauge-invariant results. The experimental tradition naturally evolved toward two-way configurations.

##### 9.4.2 The "GR is Correct" Prior

GR has been spectacularly successful. The prior probability assigned to alternatives is low, reducing motivation to design experiments specifically to test them. Resources flow toward improving precision within the GR framework rather than testing the framework itself.

##### 9.4.3 The PPN Paradigm

The PPN formalism provides a systematic way to parameterize deviations from GR. But PPN is a parameterization of the post-Newtonian limit under assumptions about which effective metric governs the sector being tested (typically solar-system dynamics and light propagation). This makes it an exceptionally powerful framework for constraining single-metric departures in those sectors, while leaving open the possibility of additional clock-sector structure that is not representable as a small set of PPN light-propagation parameters.

##### 9.4.4 Scientific Conservatism

When experiments confirm GR, they are celebrated. When anomalies appear (Pioneer anomaly, flyby anomaly), enormous effort goes into finding conventional explanations. This is scientifically appropriate—extraordinary claims require extraordinary evidence, and GR has earned its status through a century of successful predictions. The point is not that this conservatism is wrong, but that it shapes which experiments get funded and performed.

### 9.5 The Broader Context

##### 9.5.1 Dark Matter and Dark Energy

The standard cosmological model assigns ~95% of the universe to dark matter and dark energy. In TEP, those terms are not fundamental substances; they are reconstruction labels inferred when gravitational and cosmological observations are analyzed under GR/FLRW assumptions without temporal-transport structure.

If GR is not the complete description of gravity—if TEP or another modification is required—the inferred dark sector could be partially or wholly an artifact of applying an incomplete reconstruction model. The stakes for testing GR alternatives are high.

##### 9.5.2 The Hubble Tension

The discrepancy between early-universe (CMB) and late-universe (Cepheid/SNe) measurements of the Hubble constant has reached 5σ significance. This tension could indicate new physics—potentially related to modifications of GR.

##### 9.5.3 The S₈ Tension

Similarly, measurements of matter clustering (S₈) show tension between CMB predictions and direct measurements. Modified gravity theories, including scalar-tensor theories like TEP, could potentially resolve these tensions.

### 9.6 Summary: The State of the Evidence

#### What the Experimental Canon Establishes

- GR is self-consistent to high precision

- Local Lorentz invariance has been tested to very high, sector-dependent precision

- PPN parameters match GR predictions

- No evidence for preferred-frame effects (in two-way tests)

#### Not Directly Tested by the Canonical Precision-GR Experimental Canon

- Spatial clock correlations — reported in the TEP GNSS programme (Papers 1–3, 14); independent blinded external replication remains outstanding

- Synchronization integrability (holonomy) — candidate astrophysical phase-closure evidence reported in Paper 16; engineered one-way closed-loop precision-clock tests remain outstanding

- One-way light speed isotropy across non-degenerate closed optical links

- Common-mode conformal clock coupling along shared propagation paths

#### The Underdetermination

For the classes of precision tests reviewed in this paper, and under the conditions where local Einstein equivalence holds and any disformal cone tilt is constrained to be negligible by multi-messenger bounds, GR and conformal-sector TEP can be observationally degenerate. The experimental canon therefore constrains parameter space within the standard single-metric framework but does not directly target the specific loop and correlation observables where the frameworks differ. This underdetermination is resolvable through new experimental configurations.

## 10. Conclusions

This paper has presented a systematic methodological analysis of the canonical precision tests of general relativity. The analysis reveals that these tests—while representing significant achievements in experimental physics—share structural features that, as currently configured, do not directly probe the specific loop and correlation observables that distinguish single-metric theories (GR) from two-metric alternatives such as the Temporal Equivalence Principle.

### 10.1 Principal Findings

The analysis in Sections 3–7 demonstrates that the six structural limitations identified in §1.2—two-way measurement dominance, local/global conflation, model-dependent calibration, single-path multi-messenger constraints, theory-laden data reduction, and proximity-regime screening underdetermination in the tested configuration—are not isolated issues but interconnected features of the experimental tradition.

The underdetermination is structural, not accidental. Two-way measurements evolved because they are simpler and provide gauge-invariant results. The PPN formalism, which guides most precision tests, constrains the post-Newtonian limit in the sectors it parameterizes (solar-system dynamics and light propagation). This makes it exceptionally powerful for ruling out many alternatives to GR, while leaving open the possibility of additional clock-sector structure that is not reducible to a small set of PPN light-propagation parameters.

### 10.2 What the Tests Do Establish

The critique presented here should not be misread as claiming that precision tests are worthless. They establish important facts:

- GR provides a self-consistent framework for describing gravity.

- Local Lorentz invariance has been tested to very high, sector-dependent precision.

- PPN parameters match GR predictions (γ = β = 1).

- GW–EM propagation speeds are bounded to differ by at most a $\text{few} \times 10^{-15}$ under standard emission-time assumptions (constraining disformal coupling).

- No evidence for preferred-frame effects in two-way measurements.

These are genuine constraints on the space of viable theories. Many alternatives to GR are ruled out by these tests. But TEP is not among them in the regime considered here: it can be formulated to satisfy the existing constraints while introducing additional clock-sector structure that is not directly targeted by the canonical measurement geometries.

### 10.3 The Path Forward

##### 10.3.1 Discriminating Experiments

The underdetermination is resolvable. Experiments that could distinguish GR from TEP include:

- *Triangle Holonomy Test:* Direction-reversed $\mathrm{CW} - \mathrm{CCW}$ one-way timing around a large-area ground–satellite–ground loop (§8.2.3, §8.7), where GR predicts $H_{\rm resid} = 0$ while Paper 0's canonical $\sigma = 1$ metric predicts both a zero-parameter sidereal $B_{\rm eff} = 0$ floor ($5.08\times 10^{-21}\text{–}1.51\times 10^{-20}$ s across 1,000–3,000 km MEO arcs; $3.17\times 10^{-20}$ s at $60^\circ$) and an orthogonal solar-diurnal $Z$-dressed $B_0 = +1$ signal ($1.13\times 10^{-20}\text{–}9.80\times 10^{-20}$ s).

- *Matter-Wave Interferometry:* Atom interferometers in gradiometric configurations sensitive to gradients of the scalar field $\nabla\nabla \phi$ via the conformal factor, distinguishable from GR gravity by combining with mechanical gravimeters.

- *Interplanetary Closed-Loop Timing:* AU-scale, direction-reversed loop measurements constructed from one-way time-tagged links, targeting a GR-subtracted residual holonomy analogous to the terrestrial triangle observable.

- *GNSS Correlation Replication:* Independent, blinded analysis of raw GNSS data to verify or refute the distance-structured correlations suggested by exploratory analyses within the TEP research program.

- *Optical Clock Networks:* Continental-scale networks using one-way comparisons to probe synchronization structure at $10^{-18}$ precision.

##### 10.3.2 Methodological Rationale

The dark-sector inference, the Hubble tension, and the S₈ discrepancy all suggest that current reconstruction assumptions may be incomplete. Testing two-metric alternatives to GR and FLRW addresses whether these anomalies reflect new stress-energy components or unmodeled temporal-transport structure.

Optical clocks, one-way optical links, and GNSS infrastructure already exist. Existing precision metrology can therefore be extended from parameter estimation within the single-metric GR reduction to direct experimental tests of closed-loop holonomy and multi-station clock covariance.

##### 10.3.3 Experimental Priorities

The proposed discriminating experiments can be ranked by technical feasibility, discriminating power, and resource requirements:

#### Priority Ranking for Discriminating Tests

| Priority | Experiment | Technical Feasibility | Discriminating Power | Timeline/Cost |
|---|---|---|---|---|
| 1. Highest | GNSS Correlation Replication | High (data already exists) | High (tests conformal sector) | 1-2 years / Low (computational) |
| 2. High | Optical Clock Networks (one-way) | Medium (infrastructure exists, requires protocol modification) | High (10⁻¹⁸ sensitivity) | 3-5 years / Medium (leverage existing networks) |
| 3. Medium | Triangle Holonomy (Ground-Satellite) | Medium (requires new optical links) | High (tests canonical $\sigma = 1$ sidereal floor + disformal $B_{\rm eff}$) | 5-7 years / Medium-High (new infrastructure) |
| 4. Medium | Matter-Wave Interferometry | Medium (technology maturing) | Medium (tests gradients $\nabla\nabla\phi$) | 5-10 years / Medium (lab/space) |
| 5. Lowest | Interplanetary Closed-Loop Timing | Low (requires deep space mission) | Medium (long baselines, many systematics) | 15-20 years / Very High (dedicated spacecraft) |

#### Recommended Near-Term Strategy

- Immediate (0-2 years): Independent replication of GNSS correlation analysis using raw RINEX data. This is the most cost-effective discriminating test and could provide strong evidence for or against the existence of robust distance-structured correlations on continental-to-global baselines (order $10^3\text{–}10^4$ km).

- Short-term (2-5 years): Modify existing optical clock network protocols to enable one-way comparisons. This leverages substantial existing infrastructure (European fiber network, NIST-JILA links) with minimal additional cost.

- Medium-term (5-10 years): Develop ground-based triangle holonomy test using intercontinental optical links. This requires new infrastructure but is technically feasible with current technology.

- Long-term (10+ years): Space-based holonomy tests and interplanetary missions as part of broader fundamental physics programs (e.g., ACES follow-on, dedicated deep space clocks).

Critical first step: The GNSS replication is both the highest priority and the most feasible. If independent, blinded analysis confirms robust distance-structured correlations on continental-to-global baselines (order $10^3\text{–}10^4$ km), it would provide strong motivation for the more expensive optical clock and holonomy experiments. If replication fails, any GNSS-informed interpretation would require substantial revision.

### 10.4 Concluding Remarks

#### The Central Argument

The experimental foundations of general relativity are more specialized than commonly appreciated—not because the experiments are flawed, but because they were designed to test specific predictions within an assumed framework. Two-way measurements, local comparisons, and single-path configurations excel at what they were designed for; they do not directly probe synchronization structure. The precision is high; the scope is necessarily limited.

Within the screened and disformally bounded regime defined above, TEP remains viable across the canonical precision tests reviewed here. This is not because TEP is unfalsifiable—explicit falsification criteria exist—but because the experiments that would test them have not been performed.

The path forward is clear: design and execute experiments that break the two-way symmetry. Measure holonomy. Test spatial correlations. Probe synchronization structure directly. Only then will the experimental foundations of relativistic physics be secure.

### 10.5 What the Canonical Tests Constrain (and Do Not Constrain)

Existing tests are successful within their observable class. The question is whether that class spans the discriminants required to distinguish GR from two-metric clock-sector alternatives. The following table clarifies the scope of each canonical test:

| Canonical Test | What It Constrains | What It Does Not Constrain |
|---|---|---|
| Pound-Rebka | Local redshift (clock rate ratio) | Global synchronization holonomy |
| Cassini | PPN γ, Shapiro delay (two-way light propagation) | Common-mode conformal clock response |
| GW170817 | Differential photon/graviton speed (disformal coupling) | Conformal clock-sector covariance |
| GPS | GR-consistent operational timing (self-consistent framework) | Independent one-way global synchronization |
| Optical clocks | Local potential redshift (Lorentz invariance) | Large-area loop non-integrability |

The pattern is consistent: each test constrains its intended observable with precision, but leaves orthogonal sectors—particularly those involving one-way global synchronization and spatial clock-correlation structure—largely unexplored.

### 10.6 Summary Table: The Experimental Canon

| Experiment | Claimed Result | Actual Constraint | TEP Status |
|---|---|---|---|
| Pound-Rebka (1960) | Confirms gravitational redshift | Local clock rate ratio | Compatible |
| Hafele-Keating (1972) | Confirms time dilation | Proper time on closed worldlines | Compatible |
| Gravity Probe A (1976) | Confirms GR to 7×10⁻⁵ | Two-way clock comparison | Compatible |
| GPS (1978-present) | Proves GR corrections | Self-consistency of GR model | Compatible |
| Lunar Laser Ranging (1969-present) | Nordtvedt effect null | Two-way ranging; screened $\tilde{g}_{\mu\nu} \to g_{\mu\nu}$ sector | Compatible |
| Cassini (2003) | γ = 1 to 10⁻⁵ | Two-way Shapiro delay | Compatible |
| Gravity Probe B (2011) | Confirms frame-dragging | Gyroscope precession (screened $\tilde{g}_{\mu\nu} \to g_{\mu\nu}$ sector) | Compatible |
| LIGO/Virgo (2015-present) | Detects gravitational waves | GW propagation on $g_{\mu\nu}$ | Compatible |
| GW170817 (2017) | $\vert c_g - c_\gamma\vert /c$ bounded at few × 10⁻¹⁵ (assumption-dependent) | Disformal coupling only | Compatible |
| Optical Clocks (2022) | Redshift at 10⁻¹⁸ | Local Lorentz invariance | Compatible |

Every entry in the "TEP Status" column reads "Compatible." This reflects the structural nature of the underdetermination. The experimental canon, for all its high precision, was designed to test predictions that GR and TEP share. The experiments succeed effectively at their intended purpose; they simply were not designed to probe the specific observables where GR and TEP differ.

This is not a criticism of the experimentalists who performed these measurements—their work represents significant achievements in precision physics. It is an observation about the logical structure of theory testing: to distinguish between theories, one must measure observables where they make different predictions.

## References

### Foundational Experiments

Everitt, C. W. F., et al. (2011). Gravity Probe B: Final results of a space experiment to test general relativity. *Physical Review Letters*, 106(22), 221101. [doi:10.1103/PhysRevLett.106.221101](https://doi.org/10.1103/PhysRevLett.106.221101)

Pound, R. V., & Rebka, G. A. (1960). Apparent weight of photons. *Physical Review Letters*, 4(7), 337-341. [doi:10.1103/PhysRevLett.4.337](https://doi.org/10.1103/PhysRevLett.4.337)

Pound, R. V., & Snider, J. L. (1965). Effect of gravity on gamma radiation. *Physical Review*, 140(3B), B788-B803. [doi:10.1103/PhysRev.140.B788](https://doi.org/10.1103/PhysRev.140.B788)

Hafele, J. C., & Keating, R. E. (1972). Around-the-world atomic clocks: Predicted relativistic time gains. *Science*, 177(4044), 166-168. [doi:10.1126/science.177.4044.166](https://doi.org/10.1126/science.177.4044.166)

Hafele, J. C., & Keating, R. E. (1972). Around-the-world atomic clocks: Observed relativistic time gains. *Science*, 177(4044), 168-170. [doi:10.1126/science.177.4044.168](https://doi.org/10.1126/science.177.4044.168)

Vessot, R. F. C., et al. (1980). Test of relativistic gravitation with a space-borne hydrogen maser. *Physical Review Letters*, 45(26), 2081-2084. [doi:10.1103/PhysRevLett.45.2081](https://doi.org/10.1103/PhysRevLett.45.2081)

Williams, J. G., Turyshev, S. G., & Boggs, D. H. (2012). Lunar laser ranging tests of the equivalence principle. *Classical and Quantum Gravity*, 29(18), 184004. [doi:10.1088/0264-9381/29/18/184004](https://doi.org/10.1088/0264-9381/29/18/184004)

Murphy, T. W. (2013). Lunar laser ranging: The millimeter challenge. *Reports on Progress in Physics*, 76(7), 076901. [doi:10.1088/0034-4885/76/7/076901](https://doi.org/10.1088/0034-4885/76/7/076901)

### Light Propagation Tests

Shapiro, I. I. (1964). Fourth test of general relativity. *Physical Review Letters*, 13(26), 789-791. [doi:10.1103/PhysRevLett.13.789](https://doi.org/10.1103/PhysRevLett.13.789)

Bertotti, B., Iess, L., & Tortora, P. (2003). A test of general relativity using radio links with the Cassini spacecraft. *Nature*, 425(6956), 374-376. [doi:10.1038/nature01997](https://doi.org/10.1038/nature01997)

Kopeikin, S., Schaefer, G., Polnarev, A., & Vlasov, I. (2006). The orbital motion of Sun and a test of general relativity using radio links with the Cassini spacecraft. *arXiv preprint*, arXiv:gr-qc/0604060. [arXiv:gr-qc/0604060](https://arxiv.org/abs/gr-qc/0604060)

Fomalont, E. B., & Kopeikin, S. M. (2003). The measurement of the light deflection from Jupiter: Experimental results. *The Astrophysical Journal*, 598(1), 704-711. [doi:10.1086/378785](https://doi.org/10.1086/378785)

### GPS and Relativistic Timekeeping

Ashby, N. (2003). Relativity in the Global Positioning System. *Living Reviews in Relativity*, 6(1), 1. [doi:10.12942/lrr-2003-1](https://doi.org/10.12942/lrr-2003-1)

Ashby, N., & Weiss, M. (1999). Global Positioning System receivers and relativity. *NIST Technical Note*, 1385.

Kouba, J., & Héroux, P. (2001). Precise Point Positioning Using IGS Orbit and Clock Products. *GPS Solutions*, 5(2), 12-28. [doi:10.1007/PL00012883](https://doi.org/10.1007/PL00012883)

Dow, J. M., Neilan, R. E., & Rizos, C. (2009). The International GNSS Service in a changing landscape of Global Navigation Satellite Systems. *Journal of Geodesy*, 83(3-4), 191-198. [doi:10.1007/s00190-008-0300-3](https://doi.org/10.1007/s00190-008-0300-3)

### GNSS Processing and Common-Mode Filtering

Dong, D., Fang, P., Bock, Y., Cheng, M. K., & Miyazaki, S. (2006). Spatiotemporal filtering using principal component analysis and Karhunen–Loève expansion approaches for regional GPS network analysis. *Journal of Geophysical Research: Solid Earth*, 111, B03405. [doi:10.1029/2005JB003806](https://doi.org/10.1029/2005JB003806)

### Modern Optical Clock Experiments

Bothwell, T., et al. (2022). Resolving the gravitational redshift across a millimetre-scale atomic sample. *Nature*, 602(7897), 420-424. [doi:10.1038/s41586-021-04349-7](https://doi.org/10.1038/s41586-021-04349-7)

Zheng, X., et al. (2022). Differential clock comparisons with a multiplexed optical lattice clock. *Nature*, 602(7897), 425-430. [doi:10.1038/s41586-021-04344-y](https://doi.org/10.1038/s41586-021-04344-y)

McGrew, W. F., et al. (2018). Atomic clock performance enabling geodesy below the centimetre level. *Nature*, 564(7734), 87-90. [doi:10.1038/s41586-018-0738-2](https://doi.org/10.1038/s41586-018-0738-2)

Mehlstäubler, T. E., Grosche, G., Lisdat, C., Schmidt, P. O., & Denker, H. (2018). Atomic clocks for geodesy. *Reports on Progress in Physics*, 81(6), 064401. [doi:10.1088/1361-6633/aab409](https://doi.org/10.1088/1361-6633/aab409)

### Gravitational Wave Observations

Abbott, B. P., et al. (LIGO Scientific Collaboration and Virgo Collaboration) (2017). GW170817: Observation of gravitational waves from a binary neutron star inspiral. *Physical Review Letters*, 119(16), 161101. [doi:10.1103/PhysRevLett.119.161101](https://doi.org/10.1103/PhysRevLett.119.161101)

Abbott, B. P., et al. (2017). Gravitational waves and gamma-rays from a binary neutron star merger: GW170817 and GRB 170817A. *The Astrophysical Journal Letters*, 848(2), L13. [doi:10.3847/2041-8213/aa920c](https://doi.org/10.3847/2041-8213/aa920c)

### Resonator and Lorentz Invariance Tests

Michelson, A. A., & Morley, E. W. (1887). On the relative motion of the Earth and the luminiferous ether. *American Journal of Science*, 34(203), 333-345.

Kennedy, R. J., & Thorndike, E. M. (1932). Experimental establishment of the relativity of time. *Physical Review*, 42(3), 400-418. [doi:10.1103/PhysRev.42.400](https://doi.org/10.1103/PhysRev.42.400)

Brillet, A., & Hall, J. L. (1979). Improved laser test of the isotropy of space. *Physical Review Letters*, 42(9), 549-552. [doi:10.1103/PhysRevLett.42.549](https://doi.org/10.1103/PhysRevLett.42.549)

Müller, H., Herrmann, S., Braxmaier, C., Schiller, S., & Peters, A. (2003). Modern Michelson–Morley experiment using cryogenic optical resonators. *Physical Review Letters*, 91(2), 020401. [doi:10.1103/PhysRevLett.91.020401](https://doi.org/10.1103/PhysRevLett.91.020401) [arXiv:physics/0305117](https://arxiv.org/abs/physics/0305117)

Herrmann, S., et al. (2009). Rotating optical cavity experiment testing Lorentz invariance at the 10⁻¹⁷ level. *Physical Review D*, 80(10), 105011. [doi:10.1103/PhysRevD.80.105011](https://doi.org/10.1103/PhysRevD.80.105011)

Nagel, M., et al. (2015). Direct terrestrial test of Lorentz symmetry in electrodynamics to 10⁻¹⁸. *Nature Communications*, 6, 8174. [doi:10.1038/ncomms9174](https://doi.org/10.1038/ncomms9174)

### PPN Formalism and Tests of Gravity

Will, C. M. (2014). The confrontation between general relativity and experiment. *Living Reviews in Relativity*, 17(1), 4. [doi:10.12942/lrr-2014-4](https://doi.org/10.12942/lrr-2014-4)

Will, C. M. (2018). *Theory and Experiment in Gravitational Physics* (2nd ed.). Cambridge University Press.

### Philosophy of Space and Time

Reichenbach, H. (1958). *The Philosophy of Space and Time*. Dover Publications. (Original work published 1928)

Grünbaum, A. (1973). *Philosophical Problems of Space and Time* (2nd ed.). D. Reidel Publishing Company.

Malament, D. (1977). Causal theories of time and the conventionality of simultaneity. *Noûs*, 11(3), 293-300. [doi:10.2307/2214766](https://doi.org/10.2307/2214766)

Salmon, W. C. (1977). The philosophical significance of the one-way speed of light. *Noûs*, 11(3), 253-292. [doi:10.2307/2214765](https://doi.org/10.2307/2214765)

Franklin, A. (1986). *The Neglect of Experiment*. Cambridge University Press.

### Scalar-Tensor Theories and Modified Gravity

Brans, C., & Dicke, R. H. (1961). Mach's principle and a relativistic theory of gravitation. *Physical Review*, 124(3), 925-935. [doi:10.1103/PhysRev.124.925](https://doi.org/10.1103/PhysRev.124.925)

Bekenstein, J. D. (2004). Relativistic gravitation theory for the modified Newtonian dynamics paradigm. *Physical Review D*, 70(8), 083509. [doi:10.1103/PhysRevD.70.083509](https://doi.org/10.1103/PhysRevD.70.083509)

Zumalacárregui, M., & García-Bellido, J. (2014). Transforming gravity: From derivative couplings to matter to second-order scalar-tensor theories beyond the Horndeski Lagrangian. *Physical Review D*, 89(6), 064046. [doi:10.1103/PhysRevD.89.064046](https://doi.org/10.1103/PhysRevD.89.064046)

### TEP Research Program

Smawfield, M. L. (2025). *Temporal Equivalence Principle: Dynamic Time & Emergent Light Speed*. Preprint (Jakarta). Zenodo. DOI: [10.5281/zenodo.16921911](https://doi.org/10.5281/zenodo.16921911) (Paper 0)

Smawfield, M. L. (2025). *Global Time Echoes: Distance-Structured Correlations in GNSS Clocks*. Preprint (Jaipur). Zenodo. DOI: [10.5281/zenodo.17127229](https://doi.org/10.5281/zenodo.17127229) (Paper 1)

Smawfield, M. L. (2025). *Global Time Echoes: 25-Year Analysis of CODE Precise Clock Products*. Preprint (Cairo). Zenodo. DOI: [10.5281/zenodo.17517141](https://doi.org/10.5281/zenodo.17517141) (Paper 2)

Smawfield, M. L. (2025). *Global Time Echoes: Raw RINEX Consistency Test*. Preprint (Kathmandu). Zenodo. DOI: [10.5281/zenodo.17860166](https://doi.org/10.5281/zenodo.17860166) (Paper 3)

Smawfield, M. L. (2025). *Temporal-Spatial Coupling in Gravitational Lensing: A Reinterpretation of Dark Matter Observations*. Preprint (Tortola). Zenodo. DOI: [10.5281/zenodo.17982540](https://doi.org/10.5281/zenodo.17982540) (Paper 4)

Smawfield, M. L. (2025). *Global Time Echoes: Empirical Synthesis*. Preprint (Singapore). Zenodo. DOI: [10.5281/zenodo.18004832](https://doi.org/10.5281/zenodo.18004832) (Paper 5)

Smawfield, M. L. (2025). *Temporal Topology Saturation Scale: Cross-Scale Consistency of ρ_T*. Preprint (New Delhi). Zenodo. DOI: [10.5281/zenodo.18064365](https://doi.org/10.5281/zenodo.18064365) (Paper 6)

Smawfield, M. L. (2025). *The Soliton Wake: Exploring RBH-1 as a Temporal Topology Candidate*. Preprint (Blantyre). Zenodo. DOI: [10.5281/zenodo.18059250](https://doi.org/10.5281/zenodo.18059250) (Paper 7)

Smawfield, M. L. (2025). *Global Time Echoes: Optical-Domain Consistency Test via Satellite Laser Ranging*. Preprint (Mombasa). Zenodo. DOI: [10.5281/zenodo.18064581](https://doi.org/10.5281/zenodo.18064581) (Paper 8)

Smawfield, M. L. (2025). *What Do Precision Tests of General Relativity Actually Measure?*. Preprint (Istanbul). Zenodo. DOI: [10.5281/zenodo.18109760](https://doi.org/10.5281/zenodo.18109760) (Paper 9 — this work)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Suppressed Density Scaling in Globular Cluster Pulsars*. Preprint (Caracas). Zenodo. DOI: [10.5281/zenodo.18165798](https://doi.org/10.5281/zenodo.18165798) (Paper 10)

Smawfield, M. L. (2026). *The Cepheid Bias: Resolving the Hubble Tension*. Preprint (Kingston upon Hull). Zenodo. DOI: [10.5281/zenodo.18209702](https://doi.org/10.5281/zenodo.18209702) (Paper 11)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: A Unified Resolution to the JWST High-Redshift Anomalies*. Preprint (Kos). Zenodo. DOI: [10.5281/zenodo.19000827](https://doi.org/10.5281/zenodo.19000827) (Paper 12)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Temporal Shear Recovery in Gaia DR3 Wide Binaries*. Preprint (Kilifi). Zenodo. DOI: [10.5281/zenodo.19102061](https://doi.org/10.5281/zenodo.19102061) (Paper 13)

Smawfield, M. L. (2026). *Global Time Echoes: MGEX Multi-GNSS Clock Replication, 2025–2026*. Preprint (Suva). Zenodo. DOI: [10.5281/zenodo.20572726](https://doi.org/10.5281/zenodo.20572726) (Paper 14)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Clock-Sector Response in the Earth Flyby Anomaly*. Preprint (Yogyakarta). Zenodo. DOI: [10.5281/zenodo.19454862](https://doi.org/10.5281/zenodo.19454862) (Paper 15)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Synchronization Holonomy in Pulsar Scintillation*. Preprint (Sintra). Zenodo. DOI: [10.5281/zenodo.19454619](https://doi.org/10.5281/zenodo.19454619) (Paper 16)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Lunar Laser Ranging and the Nordtvedt Effect*. Preprint (Lucknow). Zenodo. DOI: [10.5281/zenodo.19446028](https://doi.org/10.5281/zenodo.19446028) (Paper 17)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Native hi_class Conformal Implementation, Linear Perturbation Closure, and CMB Acoustic Peak Preservation*. Preprint (Cambridge). Zenodo. DOI: [10.5281/zenodo.20572722](https://doi.org/10.5281/zenodo.20572722) (Paper 18)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: A Blind-Prediction Residual Test in Multiply-Imaged Supernovae*. Preprint (Lisboa). Zenodo. DOI: [10.5281/zenodo.20572719](https://doi.org/10.5281/zenodo.20572719) (Paper 19)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: A Sidereal Modulation Audit of LHC Luminosity Data*. Preprint (Hanoi). In preparation. (Paper 20)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: A Standard-Siren Test of Bi-Metric Gravitational-Wave Propagation*. Preprint (Maputo). Zenodo. DOI: [10.5281/zenodo.20572695](https://doi.org/10.5281/zenodo.20572695) (Paper 22)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: The Dirac Limit of Dynamical Proper Time*. Preprint (Qatar). Zenodo. DOI: [10.5281/zenodo.20572697](https://doi.org/10.5281/zenodo.20572697) (Paper 23)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Fermion Spin as Temporal-Orientation Holonomy*. Preprint (Paris). In preparation. (Paper 24)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Disformal Kinematics and the Measurement Landscape*. Preprint (Kuala Lumpur). In preparation. (Paper 25)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: A Covariant Alternative to Cosmic Expansion*. Preprint (Athens). Zenodo. DOI: [10.5281/zenodo.20370143](https://doi.org/10.5281/zenodo.20370143) (Paper 26)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Temporal Horizon Cosmology and the Absence of a Physical Big Bang Singularity*. Preprint (Thika). Zenodo. DOI: [10.5281/zenodo.20723059](https://doi.org/10.5281/zenodo.20723059) (Paper 27)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Black Holes and the Temporal Horizon*. Preprint (Bahrain). Zenodo. DOI: [10.5281/zenodo.21677826](https://doi.org/10.5281/zenodo.21677826) (Paper 28)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Dynamical Proper Time and the Illusion of Primordial Deuterium*. Preprint (Dubai). Zenodo. DOI: [10.5281/zenodo.21841147](https://doi.org/10.5281/zenodo.21841147) (Paper 29)

Smawfield, M. L. (2026). *The Mount Wilson Paradigm: Restoring the Eternal Universe via the Temporal Equivalence Principle*. Preprint (Harare). Zenodo. DOI: [10.5281/zenodo.21954257](https://doi.org/10.5281/zenodo.21954257) (Paper 30)

Smawfield, M. L. (2026). *Cosmological Voids vs Temporal Shear: An Empirical Falsification of Kinematic Hubble Tension Solutions*. Preprint (Valencia). Zenodo. DOI: [10.5281/zenodo.22150139](https://doi.org/10.5281/zenodo.22150139) (Paper 31)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Phase-Resolved Spatial Clock Priors for GNSS Outage Bridging*. Preprint (Pune). Zenodo. DOI: [10.5281/zenodo.23704945](https://doi.org/10.5281/zenodo.23704945) (Paper 33)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Gaia DR4 Wide-Binary Screening, Environmental Modulation, and Cross-Scale Astrometric Tests*. Preprint (Delphi). Zenodo. DOI: [10.5281/zenodo.25323197](https://doi.org/10.5281/zenodo.25323197) (Paper 35)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: A Proper-Time Domain Boundary in the Outer Solar System*. Preprint (Addis Ababa). Zenodo. DOI: [10.5281/zenodo.22858190](https://doi.org/10.5281/zenodo.22858190) (Paper 36)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Localized Proper-Time Gradients and the Spatial Proximity of Discordant Pairs*. Preprint (Pasadena). Zenodo. DOI: [10.5281/zenodo.22938153](https://doi.org/10.5281/zenodo.22938153) (Paper 37)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Environmental Screening and Survey Systematics in Euclid DR1*. Preprint (Ephesus). Zenodo. DOI: [10.5281/zenodo.25837730](https://doi.org/10.5281/zenodo.25837730) (Paper 38, G38-TEP-EUC)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Environmental Screening Across Local Volume Dwarf Galaxies*. Preprint (Dar es Salaam). Zenodo. DOI: [10.5281/zenodo.25837728](https://doi.org/10.5281/zenodo.25837728) (Paper 39, G39-TEP-DWF)

Smawfield, M. L. (2026). *Temporal Equivalence Principle: Lunar Tidal Modulation in Piezoelectric Quartz and Atomic GNSS Clocks*. Preprint (Zanzibar). Zenodo. DOI: [10.5281/zenodo.25837726](https://doi.org/10.5281/zenodo.25837726) (Paper 40, B40-TEP-QTZ)

### Galileo Eccentric Orbit Tests

Delva, P., et al. (2018). A new test of gravitational redshift using Galileo satellites: The GREAT experiment. *Comptes Rendus Physique*, 20(3), 176-182. [doi:10.1016/j.crhy.2019.04.002](https://doi.org/10.1016/j.crhy.2019.04.002)

Herrmann, S., et al. (2018). Test of the gravitational redshift with Galileo satellites in an eccentric orbit. *Physical Review Letters*, 121(23), 231102. [doi:10.1103/PhysRevLett.121.231102](https://doi.org/10.1103/PhysRevLett.121.231102)

### ACES Mission and Space Clocks

Cacciapuoti, L., & Salomon, C. (2009). Space clocks and fundamental tests: The ACES experiment. *The European Physical Journal Special Topics*, 172(1), 57-68. [doi:10.1140/epjst/e2009-01041-7](https://doi.org/10.1140/epjst/e2009-01041-7)

Savalle, E., Guerlin, C., Delva, P., Meynadier, F., le Poncin-Lafitte, C., & Wolf, P. (2019). Gravitational redshift test with the future ACES mission. *Classical and Quantum Gravity*. [doi:10.1088/1361-6382/ab4f25](https://doi.org/10.1088/1361-6382/ab4f25) [arXiv:1907.12320](https://arxiv.org/abs/1907.12320)

Savalle, E., et al. (2024). Atomic Clock Ensemble in Space. *arXiv preprint*, [arXiv:2411.02912](https://arxiv.org/abs/2411.02912).

### Deep Space Atomic Clock

Burt, E. A., et al. (2021). Demonstration of a trapped-ion atomic clock in space. *Nature*, 595(7865), 43-47. [doi:10.1038/s41586-021-03571-7](https://doi.org/10.1038/s41586-021-03571-7)

Ely, T. A., et al. (2021). Results of the Deep Space Atomic Clock deep space navigation analog experiment. *Journal of Spacecraft and Rockets*, 59(4), 1294-1310. [doi:10.2514/1.A35334](https://doi.org/10.2514/1.A35334)

### Equivalence Principle Tests

Touboul, P., et al. (2017). MICROSCOPE mission: First results of a space test of the equivalence principle. *Physical Review Letters*, 119(23), 231101. [doi:10.1103/PhysRevLett.119.231101](https://doi.org/10.1103/PhysRevLett.119.231101)

Touboul, P., et al. (2022). MICROSCOPE mission: Final results of the test of the equivalence principle. *Physical Review Letters*, 129(12), 121102. [doi:10.1103/PhysRevLett.129.121102](https://doi.org/10.1103/PhysRevLett.129.121102)

### Optical Clock Networks and Fiber Links

Lisdat, C., et al. (2016). A clock network for geodesy and fundamental science. *Nature Communications*, 7, 12443. [doi:10.1038/ncomms12443](https://doi.org/10.1038/ncomms12443)

Clivati, C., et al. (2022). Coherent optical-fiber link across Italy and France. *Physical Review Applied*, 18(5), 054009. [doi:10.1103/PhysRevApplied.18.054009](https://doi.org/10.1103/PhysRevApplied.18.054009)

Caldwell, E. D., et al. (2023). Quantum-limited optical time transfer for future geosynchronous links. *Nature*, 618(7966), 721-726. [doi:10.1038/s41586-023-06032-5](https://doi.org/10.1038/s41586-023-06032-5)

Pizzocaro, M., et al. (2026). International optical clock comparison using the European optical fiber network. *Physical Review Research*, 8, 033250. [doi:10.1103/l4bh-ryxs](https://doi.org/10.1103/l4bh-ryxs) (Dataset: [doi:10.5281/zenodo.16539534](https://doi.org/10.5281/zenodo.16539534))

### Test Theories and Synchronization

Mansouri, R., & Sexl, R. U. (1977). A test theory of special relativity: I. Simultaneity and clock synchronization. *General Relativity and Gravitation*, 8(7), 497-513. [doi:10.1007/BF00762634](https://doi.org/10.1007/BF00762634)

Colladay, D., & Kostelecký, V. A. (1998). Lorentz-violating extension of the Standard Model. *Physical Review D*, 58(11), 116002. [doi:10.1103/PhysRevD.58.116002](https://doi.org/10.1103/PhysRevD.58.116002)

Mattingly, D. (2005). Modern tests of Lorentz invariance. *Living Reviews in Relativity*, 8(1), 5. [doi:10.12942/lrr-2005-5](https://doi.org/10.12942/lrr-2005-5)

Kostelecký, V. A., & Russell, N. (2011). Data tables for Lorentz and CPT violation. *Reviews of Modern Physics*, 83(1), 11-31. [doi:10.1103/RevModPhys.83.11](https://doi.org/10.1103/RevModPhys.83.11)

### GNSS Common-Mode Errors

Wdowinski, S., et al. (1997). Southern California permanent GPS geodetic array: Spatial filtering of daily positions for estimating coseismic and postseismic displacements. *Journal of Geophysical Research*, 102(B8), 18057-18070. [doi:10.1029/97JB01378](https://doi.org/10.1029/97JB01378)

### Scalar-Tensor Constraints from GW170817

Langlois, D., Saito, R., Yamauchi, D., & Noui, K. (2018). Scalar-tensor theories and modified gravity in the wake of GW170817. *Physical Review D*, 97(6), 061501. [doi:10.1103/PhysRevD.97.061501](https://doi.org/10.1103/PhysRevD.97.061501)

Ezquiaga, J. M., & Zumalacárregui, M. (2017). Dark energy after GW170817: Dead ends and the road ahead. *Physical Review Letters*, 119(25), 251304. [doi:10.1103/PhysRevLett.119.251304](https://doi.org/10.1103/PhysRevLett.119.251304)

### Pioneer Anomaly

Anderson, J. D., et al. (2002). Study of the anomalous acceleration of Pioneer 10 and 11. *Physical Review D*, 65(8), 082004. [doi:10.1103/PhysRevD.65.082004](https://doi.org/10.1103/PhysRevD.65.082004)

Turyshev, S. G., et al. (2012). Support for the thermal origin of the Pioneer anomaly. *Physical Review Letters*, 108(24), 241101. [doi:10.1103/PhysRevLett.108.241101](https://doi.org/10.1103/PhysRevLett.108.241101)

### Cosmological Tensions

Riess, A. G., et al. (2022). A comprehensive measurement of the local value of the Hubble constant with 1 km s⁻¹ Mpc⁻¹ uncertainty from the Hubble Space Telescope and the SH0ES Team. *The Astrophysical Journal Letters*, 934(1), L7. [doi:10.3847/2041-8213/ac5c5b](https://doi.org/10.3847/2041-8213/ac5c5b)

Di Valentino, E., et al. (2021). In the realm of the Hubble tension—a review of solutions. *Classical and Quantum Gravity*, 38(15), 153001. [doi:10.1088/1361-6382/ac086d](https://doi.org/10.1088/1361-6382/ac086d)

Mörtsell, E., Johansson, J., Goobar, A., et al. (2026). Follow-up of SN 2025wny V: Lens Modelling and Cosmography of a Strongly Lensed Superluminous Supernova at $z = 2.015$ using Space Data. *arXiv preprint*, [arXiv:2608.28430](https://arxiv.org/abs/2608.28430).

## Data Availability & Reproducibility

This work follows open-science practices. All results are fully reproducible from the analysis code and documentation provided. As a theoretical/methodological analysis paper, this work synthesizes established experimental results from the published literature rather than generating new primary data; the MEO triangle-holonomy sensitivity tables in Section 8.2 are regenerated deterministically by `scripts/compute_meo_holonomy_benchmarks.py` (archived in `results/meo_holonomy_benchmarks.json`) against pinned Paper 0 implementations (`TEP/scripts/steps/step_15_holonomy_amplitude.py` and `TEP/scripts/steps/step_88_microscopic_disformal_eft_closure.py`, DOI: [10.5281/zenodo.16921911](https://doi.org/10.5281/zenodo.16921911)) with SHA-256 provenance hashes recorded in the JSON output.

### Repository & Code

GitHub Repository: [github.com/matthewsmawfield/TEP-EXP](https://github.com/matthewsmawfield/TEP-EXP)

The repository contains the complete manuscript source, methodological framework documentation, and citation bibliography for this theoretical analysis of precision tests of General Relativity.

#### Repository Structure

```
TEP-EXP/
├── A9-TEP-EXP-v0.12-Istanbul.md  # Generated Markdown manuscript
├── site/
│   ├── components/            # HTML manuscript sections
│   │   ├── 1_abstract.html
│   │   ├── 2_introduction.html
│   │   ├── 3_methodology.html
│   │   ├── 4_redshift_tests.html
│   │   ├── 5_time_dilation_tests.html
│   │   ├── 6_light_propagation_tests.html
│   │   ├── 7_multimessenger.html
│   │   ├── 8_resonator_tests.html
│   │   ├── 9_discriminating_tests.html
│   │   ├── 10_discussion.html
│   │   ├── 11_conclusions.html
│   │   ├── 12_references.html
│   │   └── 13_reproducibility.html
│   ├── public/                # Static assets
│   └── manifest.json          # Site configuration
├── results/
│   └── meo_holonomy_benchmarks.json      # Archived MEO holonomy benchmarks + Paper 0 SHA-256 provenance
├── scripts/
│   ├── compute_meo_holonomy_benchmarks.py # Recomputes R6 and R22 MEO holonomy benchmarks from Paper 0
│   └── utils/                 # Utility scripts
│       └── process_pdf.py     # PDF generation helper
├── requirements.txt           # Python dependencies
├── CITATION.cff               # Citation metadata
└── README.md                  # Repository documentation
```

### Data Provenance

This is a theoretical and methodological analysis paper. All experimental data referenced is from published literature with full citations provided. Key referenced experiments include:

- Pound-Rebka (1960) and Pound-Snider (1965): Gravitational redshift measurements

- Hafele-Keating (1972): Atomic clock transport experiments

- Vessot et al. (1980): Gravity Probe A rocket experiment

- Gravity Probe B (2011): Frame-dragging and geodetic precession

- GW170817 (2017): Gravitational wave multi-messenger event

- Modern cavity experiments: Lorentz invariance tests

### Reproduction Instructions

#### Quick Start (Manuscript Build)

```
# 1. Clone repository
git clone https://github.com/matthewsmawfield/TEP-EXP.git
cd TEP-EXP

# 2. Install dependencies (for PDF generation)
pip install -r requirements.txt

# 3. Build manuscript website
cd site
npm install
npm run build

# 4. Output will be in site/dist/
```

#### System Requirements

- Node.js 16+ (for site building)

- Python 3.8+ (optional, for PDF processing utilities)

- Storage: < 100 MB

#### Manuscript Generation

The manuscript is built from modular HTML components defined in `site/manifest.json`. To modify content, edit the relevant component files in `site/components/` and rebuild:

```
cd site
npm run build
```

### Methodological Documentation

This paper provides a taxonomical analysis of precision GR tests, examining:

- Gauge-invariant vs. convention-dependent observables — what experiments actually measure

- Two-way vs. one-way measurement protocols — differential vs. absolute tests

- Local vs. global test geometries — closed-loop vs. open-path configurations

- Single-path vs. multipath configurations — holonomy-sensitive tests

### Software Versions

- Node.js 16+

- Python 3.8+ (optional)

---

*This document was automatically generated from the TEP-EXP research site. For the interactive version with figures and enhanced formatting, visit: https://mlsmawfield.com/tep/exp/*

*Related Work:*
- [TEP Theory](https://doi.org/10.5281/zenodo.16921911) (Foundational framework)
- [TEP-GNSS I](https://doi.org/10.5281/zenodo.17127229) (Multi-Center Analysis)
- [TEP-GNSS II](https://doi.org/10.5281/zenodo.17517141) (25-Year Analysis)
- [TEP-GNSS III](https://doi.org/10.5281/zenodo.17860166) (Raw RINEX Validation)

*Source code available at: https://github.com/matthewsmawfield/TEP-EXP*
