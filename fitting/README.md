# fitting/: analytic fits of the Shussman–Heizler / Menahem solver solutions

Goal: one self-contained document per paper test giving the configuration, the dimensional
analysis, the fronts, the fitted hydrodynamic profiles with their errors, the substitution
y = m/m_f(t) (and y_s = m/m_s(t)), the conversion to Eulerian x, and the energies.
Plan and outcome: [PLAN_tests3to6.md](PLAN_tests3to6.md).

Code that generates these docs lives in `project3_code/src/fitting/` (see the last section).

## Layout

| Path | What it is | Status / relevance |
|---|---|---|
| `tests/testN_*/testN_formulas.tex/.pdf` | **Final per-test documents, Tests 1–6** (configuration, exact exponents, fronts, fits + errors, substitution of y and y_s, Eulerian x, energies, verification). Generated 2026-11-16 by `project3_code/src/fitting/test_docs/run.py`. | **Current.** |
| `tests/testN_*/figs/`, `testN_fit_parameters.json` | Figures of each doc; all fit coefficients and scales in machine-readable form. | Current. |
| `tests/test1_Au_constT/legacy_piecewise_formulas.tex/.pdf` | The previous Test 1 doc (was `piecewise_analytic_formulas.tex`). | Superseded by `test1_formulas`; kept for reference (its known issues are listed below). |
| `templates/piecewise_analytic_formulas_template.tex` | Template of the legacy doc, filled by `fitting/legacy_ictt29/print_fitted_formulas.py`. | Legacy (Test 1 only). The new generator writes LaTeX directly. |
| `theory/Eulerian_coordinate_derivation.tex/.pdf` | **Derivations:** self-similar ansatz, x(m,t), boundary and ablation-front positions, bath temperature, flux, energy integrals, stitching, near-front asymptotics. | Keep as the derivation reference. |
| `theory/analytic_profiles_summary.tex/.pdf` | All general formulas (sub + shock, Lagrangian + Eulerian, energies, albedo/bath) and numbers for Tests 1 and 2. | General-formula part current; its Part 3 (single power-law fits) is superseded. Note: it writes m_s = m_f + m_shocked, whereas the solver (and the new docs) measure m from the surface for both regions. |
| `references/*.pdf` | Shussman–Heizler paper, subsonic and piston-shock derivations, bath temperature. | Sources. |
| `archive/simulation_setup.*` | Config sheet for Tests 1–2. | Superseded by §1 of each test doc. |
| `archive/fitting_setup.*` | Supersonic Henyey-wave verification case (also called "Test 1"). | Unrelated to the paper tests; history only. |
| `.gitignore` | LaTeX build files. | |

## The six tests

| Test | Material | ω | Drive | Solver preset (`presets_config.py`) | Doc |
|---|---|---|---|---|---|
| 1 | Au | 0 | T_s = 1 HeV (τ = 0) | `PRESET_FIG_8_CONSTANT_TEMPERATURE` | `tests/test1_Au_constT/` |
| 2 | Au | 0 | T_s = (t/ns)^(158/1285) HeV, constant surface flux | `PRESET_FIG_9_CONSTANT_FLUX` | `tests/test2_Au_constF/` |
| 3 | Au | +0.5 | τ = 0 | `CONSTANT_TEMPERATURE_OMEGA_0_5_FULL` | `tests/test3_Au_omega+0.5/` |
| 4 | Au | −0.5 | τ = 0 | `CONSTANT_TEMPERATURE_OMEGA_MINUS_0_5_FULL` | `tests/test4_Au_omega-0.5/` |
| 5 | Cu | 0 | τ = 0 | `PRESET_COPPER_CONST_TEMPERATURE` | `tests/test5_Cu_constT/` |
| 6 | Al | 0 | τ = 0 | `PRESET_ALUMINUM_CONST_TEMPERATURE` | `tests/test6_Al_constT/` |

Note: −43/96 is not Test 2's drive. It is τ_s = c_p, the time exponent of the ablation
pressure that drives the shock in Tests 1, 3 and 4 (p_abl ∝ t^(−43/96)).

## Known issues of the legacy Test 1 doc (all resolved in the new `test1_formulas`)

1. **Shock-region T time power.** The doc uses T ∝ t^0.13717 (`T_pow = (τ_s + 0.86(τ_s+2)/2)/1.6` in
   `print_fitted_formulas.py`). For ω = 0 the shocked v = V_s v₀ is time-independent (the doc's own
   ρ has no t), so the EOS gives T ∝ t^(τ_s/β) = t^(−0.27995). Needs checking.
2. **Shock-region T fit diverges at the shock front:** `0.0038 − 6.828(1−y_s)^(−1.062) + 8.035(1−y_s)^(0.997)` → −∞ as y_s → 1.
3. **Sign of the EOS exponent** in the boxed shock ρ: written `(p/(r f T^β))^(−1.16279)`; it should be `^(+1/(1−μ)) = +1.16279`
   (the non-boxed version is correct).
4. **Mixed units in the shock EOS lines:** `f_Kelvin = 6730.91` needs p in Ba and T in K, while p(m,t) is given in MBar.
5. **Sub velocity fit at its bounds:** three coefficients of U_left sit at exactly −50 and one of U_right at −20
   (the bounds in `sub_fitting.py`); max error 91 % (U), 38 % (P), 42 % (ρ) near the front, where the profiles → 0.
6. **Shock drive is the rounded preset** `PRESET_FIG_7…` with P₀ = 2.71 MBar instead of the value derived from
   the sub solution, p₀,s = P_f A^(a₃) B^(b₃) ≈ 2.73 MBar at 1 ns (~0.7 %). `data_loader.get_shock_similarity_solver`
   already derives it when `P0_Barye is None`, so passing the Marshak preset fixes this.
7. Typos: `b_u = \frac{-mu}{…}` (missing backslash); `g_Kelvin` units listed as erg/g.
8. Mass coordinate of the shock region: `test1_formulas` uses y_s = m/m_s(t) with m from the boundary, while
   `analytic_profiles_summary` writes m_s = m_f + m_shocked. State one convention.

## Code (in `project3_code/src/fitting/`: `test_docs/` current, `core/` the shared fit families, `legacy_ictt29/` the June ICTT-29 scripts)

| Script | Role |
|---|---|
| **`test_docs/`** | **Generator of the six per-test docs** (see its README). |
| `print_fitted_formulas.py` | Legacy: fills `templates/…template.tex` → `tests/test1_Au_constT/test1_formulas.tex` (Test 1 only). **Would overwrite the new Test 1 doc; use `test_docs/` instead.** |
| `sub_fitting.py`, `shock_fitting.py` | Candidate competitions for the sub (heat) and shock profiles; produce the coefficients. |
| `full_fitting.py`, `full_fitting_eulerian.py`, `plot_xt.py`, `energy_fitting.py` | Verification plots (m-space, x-space, fronts, energies) against the solver and the simulation; already run Tests 1 and 2. |
| `print_formulas.py` | Exact-fraction exponents and solver expressions (no fits). |
| `data_loader.py` | Cached solver/simulation loading (`results/ictt/cache/`). |

## Findings made while generating the docs (2026-11-16)

1. **Subsonic solution near the surface is not converged in the original solver.** `SubsonicHeatWave` integrates with dopri5 defaults
   (rtol 1e-6); evaluated on a grid, U, V, P change by up to ~15 % for y ≲ 0.03 between grids. Re-shooting with rtol 1e-11 changes ξ_f, P_f by < 1e-5
   and makes the profiles grid-independent (`test_docs/tight.py`).
2. **P(0) = 0 cannot be reached:** P(0) as a function of P_f has a minimum ≈ 1.6e-3 (Au). The exact solution has V → ∞, P → 0 at the surface
   (isothermal expansion into vacuum), so U(0) and the boundary position x_b are set by this regularisation. The outer 5 % of the ablated mass
   spans most of the blow-off width (Test 1 at 2 ns: x_b = −609 µm, element y = 0.05 at −222 µm) and holds ~40 % of the ablated kinetic energy.
   Fits are therefore made for y ≥ 0.05; x_b and the layer's energy are quoted with this caveat.
3. **Test 4:** m_f > m_s (ŷ > 1) for t < 0.094 ns; the patched solution needs t ≫ 0.1 ns.
4. **Test 3:** m_f/m_s ∝ t^(−1/576): the patched problem is self-similar to a very good approximation.
5. The shocked-region temperature follows T ∝ t^(τ_s/β) for ω = 0 (Test 1: −215/768), not t^0.137 as in the legacy doc.
6. Piston-side exponent of V_s (entropy layer): e_V = [τ_s/γ + ω(τ_s+2)/(2−ω)] / [(τ_s+2)(1−ω)/(2−ω)], exact, confirmed numerically for all tests.
