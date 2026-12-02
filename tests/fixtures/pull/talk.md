---
style: talk.style.toml
---

## Pull

### Pull copies **text** edits

> - First bullet
> - Second bullet

```scene
doc box "Document" @200,450 480x110
docn note "190 pages of prose" below=doc gap=12
impl box "Implementation" @1100,450 480x110
impln note "the compiler" below=impl gap=12
doc -> impl
eq math "x = \frac{a}{b}" @700,750 400x120
```

The first paragraph of the script.

The second paragraph of the script.

### Shared scenes keep **their look**

```scene
...
doc hi
-eq
```

Script of slide two.

### Code and **tables**

```python {#py @99,420 caption="Code"}
def f(x):
    return x + 1
```

| Method | Cases |
| --- | ---: |
| Random | 12 |

Script of slide three.
