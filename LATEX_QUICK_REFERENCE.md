# LaTeX Math Quick Reference Card

## Basic Syntax

| What You Want | LaTeX Code | Example |
|---------------|------------|---------|
| Inline math | `$...$` | The value of $x$ is 5 |
| Display math | `$$...$$` | $$E = mc^2$$ |
| Fraction | `\frac{a}{b}` | $\frac{1}{2}$ |
| Square root | `\sqrt{x}` | $\sqrt{16} = 4$ |
| Nth root | `\sqrt[n]{x}` | $\sqrt[3]{8} = 2$ |
| Exponent | `x^2` | $x^2 + y^2$ |
| Subscript | `x_i` | $x_1, x_2, x_3$ |
| Sum | `\sum_{i=1}^{n}` | $\sum_{i=1}^{n} i = \frac{n(n+1)}{2}$ |
| Integral | `\int_{a}^{b}` | $\int_{0}^{1} x^2 dx$ |
| Limit | `\lim_{x \to \infty}` | $\lim_{x \to 0} \frac{\sin x}{x} = 1$ |

## Greek Letters

| Lowercase | LaTeX | Uppercase | LaTeX |
|-----------|-------|-----------|-------|
| α | `\alpha` | Α | `\Alpha` |
| β | `\beta` | Β | `\Beta` |
| γ | `\gamma` | Γ | `\Gamma` |
| δ | `\delta` | Δ | `\Delta` |
| ε | `\epsilon` | Ε | `\Epsilon` |
| θ | `\theta` | Θ | `\Theta` |
| λ | `\lambda` | Λ | `\Lambda` |
| μ | `\mu` | Μ | `\Mu` |
| π | `\pi` | Π | `\Pi` |
| σ | `\sigma` | Σ | `\Sigma` |
| φ | `\phi` | Φ | `\Phi` |
| ω | `\omega` | Ω | `\Omega` |

## Common Operators

| Symbol | LaTeX | Symbol | LaTeX |
|--------|-------|--------|-------|
| ± | `\pm` | ∓ | `\mp` |
| × | `\times` | ÷ | `\div` |
| ≠ | `\neq` | ≈ | `\approx` |
| ≤ | `\leq` | ≥ | `\geq` |
| ∞ | `\infty` | ∂ | `\partial` |
| ∇ | `\nabla` | · | `\cdot` |

## Sets & Logic

| Symbol | LaTeX | Symbol | LaTeX |
|--------|-------|--------|-------|
| ∈ | `\in` | ∉ | `\notin` |
| ⊂ | `\subset` | ⊆ | `\subseteq` |
| ∪ | `\cup` | ∩ | `\cap` |
| ∅ | `\emptyset` | ∀ | `\forall` |
| ∃ | `\exists` | → | `\rightarrow` |
| ⇒ | `\Rightarrow` | ⇔ | `\Leftrightarrow` |

## Common Functions

| Function | LaTeX | Example |
|----------|-------|---------|
| Sine | `\sin(x)` | $\sin(\theta)$ |
| Cosine | `\cos(x)` | $\cos(\theta)$ |
| Tangent | `\tan(x)` | $\tan(\theta)$ |
| Natural log | `\ln(x)` | $\ln(e) = 1$ |
| Log base 10 | `\log(x)` | $\log(100) = 2$ |
| Exponential | `\exp(x)` or `e^x` | $e^{i\pi} + 1 = 0$ |

## Matrices

**Parentheses:**
```latex
$$
\begin{pmatrix}
a & b \\
c & d
\end{pmatrix}
$$
```

**Brackets:**
```latex
$$
\begin{bmatrix}
1 & 0 \\
0 & 1
\end{bmatrix}
$$
```

**No brackets:**
```latex
$$
\begin{matrix}
a & b \\
c & d
\end{matrix}
$$
```

## Multi-line Equations

**Aligned:**
```latex
$$
\begin{align}
x + y &= 5 \\
2x - y &= 1
\end{align}
$$
```

**Cases:**
```latex
$$
f(x) = \begin{cases}
1 & \text{if } x > 0 \\
0 & \text{if } x = 0 \\
-1 & \text{if } x < 0
\end{cases}
$$
```

## Accents & Decorations

| Symbol | LaTeX | Example |
|--------|-------|---------|
| x̂ | `\hat{x}` | $\hat{x}$ |
| x̄ | `\bar{x}` | $\bar{x}$ |
| x̃ | `\tilde{x}` | $\tilde{x}$ |
| →x | `\vec{x}` | $\vec{F}$ |
| ẋ | `\dot{x}` | $\dot{x}$ (velocity) |
| ẍ | `\ddot{x}` | $\ddot{x}$ (acceleration) |

## Spacing

| Spacing | LaTeX | Use Case |
|---------|-------|----------|
| Thin | `\,` | Between number and unit: $5\,\text{m}$ |
| Medium | `\;` | Around binary operators |
| Large | `\quad` | Between equations |
| Extra large | `\qquad` | Major separation |

## Pro Tips

1. **Always close delimiters**: Every `$` needs a closing `$`
2. **Use curly braces for groups**: `x^{10}` not `x^10`
3. **Text in equations**: Use `\text{...}` for words
4. **Long equations**: Use `\small` or split into multiple lines
5. **Test syntax**: Use online editors like Overleaf to check

## Common Mistakes

❌ `$x^10$` → x^10 (wrong subscript)  
✅ `$x^{10}$` → $x^{10}$

❌ `$$x = 5` (missing closing)  
✅ `$$x = 5$$`

❌ `$sin(x)$` → $sin(x)$ (treated as variables)  
✅ `$\sin(x)$` → $\sin(x)$

❌ `$\frac12$` (missing braces)  
✅ `$\frac{1}{2}$`

## Quick Examples

**Pythagorean Theorem:**
```latex
$$a^2 + b^2 = c^2$$
```

**Quadratic Formula:**
```latex
$$x = \frac{-b \pm \sqrt{b^2-4ac}}{2a}$$
```

**Derivative:**
```latex
$$f'(x) = \lim_{h \to 0} \frac{f(x+h)-f(x)}{h}$$
```

**Integral:**
```latex
$$\int_{a}^{b} f(x)\,dx = F(b) - F(a)$$
```

**Summation:**
```latex
$$\sum_{i=1}^{n} i = \frac{n(n+1)}{2}$$
```

**Probability:**
```latex
$$P(A|B) = \frac{P(B|A)P(A)}{P(B)}$$
```

---

**Print this card and keep it handy while taking notes!**
