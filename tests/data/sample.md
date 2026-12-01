# Пример

Линейная модель $g(x, \boldsymbol{\theta}) = \langle \boldsymbol{\theta}, \mathbf{x} \rangle$ при $\theta \in \mathbb{R}^n$
обучается минимизацией риска $\mathcal{L}$[^1]:

$$
Q(\boldsymbol{\theta}) = \frac{1}{\ell} \sum_{i=1}^{\ell} \bigl(\hat y_i - y_i\bigr)^2 .
$$

Решение — $\boldsymbol{\theta}^* = (\mathbf{F}^{\mathrm{T}} \mathbf{F})^{-1} \mathbf{F}^{\mathrm{T}} \mathbf{y}$, а матрица

$$
\mathbf{A} = \begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}, \quad \tilde{x} = \bar{x} - \alpha .
$$

| Величина | Формула |
|---|---|
| среднее | $\bar x = \frac{1}{n} \sum_i x_i$ |
| дисперсия | $\sigma^2$ |

[^1]: Риск в сноске: $Q = \mathbb{E}\,\mathcal{L}(y, \hat y)$.
