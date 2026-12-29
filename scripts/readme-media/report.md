Notes from the lab on 12 December, measured with $R = 1\,\mathrm{k\Omega}$ and $C = 1\,\mathrm{\mu F}$.

## Cutoff frequency

$$f_c = \frac{1}{2\pi RC} \approx 159\,\mathrm{Hz}$$

| Frequency | Gain measured | Gain calculated |
| --- | --- | --- |
| 50 Hz | 0.95 | 0.954 |
| 159 Hz | 0.70 | 0.707 |
| 1 kHz | 0.16 | 0.157 |

## Signal path

```mermaid
flowchart LR
  A[Function generator] --> B[RC low-pass] --> C[Oscilloscope]
```

## To do

- [x] Measure the gain at three frequencies
- [ ] Repeat with $C = 100\,\mathrm{nF}$
- [ ] Add the Bode plot to the report
