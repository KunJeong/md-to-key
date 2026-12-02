## Motivation

### **Consensus** establishes shared history

> Ethereum records transactions and runs smart contracts
> on a **shared history (blockchain)**

```scene
c1 frame "Computer" @118,426 457x309
c2 frame "Computer" @732,426 457x309
c3 frame "Computer" @1345,426 457x309
k1 box "Consensus client" in=c1 418x124
k2 box "Consensus client" in=c2 418x124
k3 box "Consensus client" in=c3 418x124
h1 box "History" @117,766 235x70
h2 box "History" @730,766 235x70
h3 box "History" @1344,766 235x70
n1 hi "New" right-of=h1 gap=84 142x70
n2 hi "New" right-of=h2 gap=84 142x70
n3 hi "New" right-of=h3 gap=84 142x70
h1 -> n1 hi
h2 -> n2 hi
h3 -> n3 hi
same red "Same history" cx=960 @0,867
```

Ethereum is a blockchain network that records transactions and executes
programs called smart contracts. Computers in the network must agree on which
blocks belong in the shared history and in what order. This agreement process
is called consensus.

Each computer runs a consensus client, a program implementing the rules for
consensus. To keep the history in sync, every client must make identical
updates to the history when given the same set of transactions.

### **Client diversity** limits impact of single failure

> Independent implementations of the same rules

```scene
...
k1 hi "Client A"
k2 hi "Client B"
k3 hi "Client C"
n1,n2,n3 box
h1 -> n1
h2 -> n2
h3 -> n3
same label
```

Ethereum uses independently developed clients of the same consensus rules,
so that a defect in one client does not necessarily affect the entire network.
But they must still agree on what to accept and reject.

### **Client disagreements** can split the network

```scene
...
k1,k2,k3 box
-same,n3
top box "Shared history + new transactions" @541,207 837x100
top -> c1,c2,c3 bend=350
a1 red bold "Accept" below=k1 gap=6
a2 red bold "Accept" below=k2 gap=6
a3 red bold "Reject" below=k3 gap=6
n1,n2 hi
h1 -> n1 hi
h2 -> n2 hi
split red "Network split" @1552,907
```

When clients disagree on these outcomes, it can split the network.

Here, the same input reaches three clients. Two accept it and extend their
histories, while another rejects it, resulting in inconsistent history, called
network split. We look for these client disagreements through differential
testing: running the same input on multiple implementations and comparing
outcomes.

<!-- 1m 15s -->

## Background

### **State transition** gives next state or rejection

```scene
info note "Information needed to process blocks,\ne.g. validators and balances" @100,270
state box "state" @87,437 300x100
block box "block" @87,590 300x100
pkg note "Packages new transactions" @93,735
stf hi "state transition\nfunction" @708,472 504x183
next blue "Next state" @1552,395 280x100
rej solid "Reject" @1552,632 280x100
or label "or" cx=1692 cy=566
state,block -> stf
stf -> next,rej
```

Our work focuses on the state transition function. New transactions arrive in
blocks. The state holds information needed to process a block, including
consensus participants, called validators, and their balances.

The state transition function takes these two inputs and either produces the
next state or rejects the input. Clients should agree on rejection and on any
resulting next state.

## Problem

### **Implicit exceptions** lead to testing gaps

> **Implicit exceptions:** exceptions hidden in operations or type behavior

```python {#pyspec @93,414 caption="PySpec"}
if prev_bal * 3 >= total_bal * 2:
```

```scene
gap mark on=pyspec match="total_bal * 2:"
outcome text "**Expected outcome:** uint64 overflow → Python exception → reject" @99,666
```

One reason tests miss such divergences is that some exception conditions are
implicit. They follow from operations and types rather than explicit checks in
the state-transition code.

Here, total balance is an unsigned 64-bit integer. Doubling it can overflow, in
which case the input should be rejected. Because this rejection is implicit,
the clients implemented it in different ways, and the official tests missed
the diverging behavior.

<!-- 3m 45s -->

## Methodology

### Each value is produced from a set of **input fields**

```scene
cond box mono square "total_bal <= UINT64_MAX / 2" @479,253 962x91
tb box mono square "total_bal" @87,626 303x90
f0 box mono square "state.validators[0].effective_balance" @793,626 1026x90
f3 box mono square "state.validators[3].effective_balance" @793,752 1026x90
fo box square "other contributing balance fields…" @793,878 1026x90
hdr label "Input fields" @808,570
sum label "Sum" @430,666
f0,f3,fo -> tb
tb -> cond out=top in=bottom:757
```

Each runtime value is produced from a set of input fields during execution.
For instance, the total balance in the target condition is a sum of certain
balances of validators in the state.

### **Input field provenance** propagates through execution

```scene
...
hdr "Field paths"
f0 "p_{0} = [validators,0,effective_balance]"
f3 "p_{3} = [validators,3,effective_balance]"
pt text mono "{p_{0}, p_{3}, …}" @94,736
pc text mono "{p_{0}, p_{3}, …}" @780,370
s0 text mono "{p_{0}}" @643,700
s3 text mono "{p_{3}}" @643,826
```

A field path represents a location in the input. Here, p₀ identifies the
zeroth validator's balance. Whenever values are combined and created during
execution, their contributing field paths, or provenance, propagate through
the values.

### **Field:** Select from target condition's provenance

```scene
...
pick mark on=pc match="{p_{0},"
chosen red "Chosen field" @754,460
```

When we reach the target condition, its provenance tells us which fields
contributed to the condition. We select one of these fields, p₀, for mutation.
