### Till arithmetic

If each unclaimed minute costs $r$ buttons, the charge for a quarter hour is $15r$.

$$
\text{change due} = \sum_{i=1}^{4} b_i - 15r
$$

### Claim routing slip

```mermaid
flowchart TD
    A["Parcel at the counter"] --> B{"Does it tick?"}
    B -->|Yes| C["Clock drawer"]
    B -->|No| D{"Is it wet?"}
    D -->|Yes| E["Umbrella stand"]
    D -->|No| F["Ordinary shelf"]
```
