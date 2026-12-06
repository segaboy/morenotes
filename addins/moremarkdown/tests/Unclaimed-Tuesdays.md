---
title: The Lost Property Office for Unclaimed Tuesdays
aliases:
  - The Tuesday Ledger
tags:
  - markdown-sampler
  - lost-and-found
shift: night
items_claimed: 3
counter_open: true
---

# The Lost Property Office for Unclaimed Tuesdays

At 11:59 on Monday night, a woman pushed a wheelbarrow up to my counter. Inside it was an entire Tuesday, still warm. She had found it in the pocket of a coat she hadn't worn since April.

“Do you have the receipt?” I asked. She tipped the wheelbarrow. It was printed on the bottom.

The ledger begins with core Markdown (CommonMark). The note properties above and the section titled **Obsidian extras** give you a second set of things to inspect. Switch between **Source mode** and **Reading view** to compare the punctuation with the rendered page.

## The counter

### Drawer seven

#### Compartment B

##### The green envelope

###### The pencil mark inside the flap

The mark reads *slightly damp*. Someone has underlined it twice in pencil, which the typist transcribed as **quite damp**. The supervisor amended it to ***actively raining***.

On the back, in another hand: _warm to the touch_, __do not iron__, and **keep the _little_ cloud upright**.

Night shift ledger
==================

Entries after midnight
----------------------

The following three scraps were filed as separate paragraphs. On the first, the typist
hit Return halfway through the sentence. That's a soft line break.

On the second, two spaces end this line.  
The stamp goes below it.

On the third, a backslash ends this line.\
The signature goes below it.

---

## Things left in the wheelbarrow

- A brass key labeled “probably.”
- An inside-out umbrella with two pockets.
  - The left pocket held a bus ticket.
  - The right pocket held these instructions:
    1. Board the next empty bus.
    2. Ring once for yesterday.
- A teaspoon that hummed when pointed west.

* Three blue buttons wrapped in wax paper.
* A paper bag marked “spare thunder.”

+ One biscuit, structural.
+ One biscuit, load-bearing.

The old ledger resumes at item seven.

7. Count the spoons.

   If one hums, count it again after moving the compass.
   The second count goes in pencil.

8. Stamp the paper bag.
9. Return the buttons to whichever coat complains first.

A second clerk used parentheses.

1) Wind the clock.
2) Listen for the second hand.
3) If you hear applause, wind it back one turn.

* * *

## Witness statements

> The umbrella was already inside out when I got here.
>
> > Then why was it dry on the outside?
>
> An excellent question. Please take a number.
>
> - First witness: the porter.
> - Second witness: the umbrella.

___

## Labels, codes, and troublesome punctuation

The clock's serial number is `TUE_0042`. The old machine prints ``press `return` once``, complete with the little marks around the key name.

The trainee tried to stamp \*URGENT\*, \#7, and \[HANDLE FLAT\]. The till produced a backslash (\\), an asterisk (&#42;), a copyright mark (&copy;), a hex-coded star (&#x2605;), and a bill for £4.

```text
 LOST PROPERTY              TICKET 0042
 ┌──────────┐
 │ TUESDAY  │     condition: lightly used
 └──────────┘     owner:     still Monday
```

The operator's notebook used a tilde fence.

~~~python
def claim_ticket(day, pocket):
    return f"One {day}, recovered from {pocket}."

print(claim_ticket("Tuesday", "a raincoat"))
~~~

A telegram arrived indented by four spaces.

    FROM: PLATFORM SIX
    STOP CLOCK HAS STARTED AGAIN STOP
    PLEASE ADVISE HOW TO STOP STOP

Four backticks can enclose a sample that contains three.

````markdown
```text
This fence is part of the exhibit.
```
````

## The address book

The clerk filed [an ordinary link](https://example.org/ "The address on the parcel"), [a full reference link][parcel desk], [a collapsed reference][], and a [shortcut reference]. The last three get their addresses from definitions elsewhere in the source.

A parcel also bore an angle-bracket URL, <https://example.org/>, and an email address, <lost-property@example.org>.

[parcel desk]: https://example.org/parcel "Parcel desk"
[collapsed reference]: https://example.org/clock
[shortcut reference]: https://example.org/umbrella

## Rubber stamps

The night clerk's stamp is a three-branched coat stand. The PNG is stored inside this note.

![Black coat-stand stamp on a white field][stamp]

A second impression doubles as a link. Click the stamp to visit the address on the parcel.

[![A second impression of the coat-stand stamp][stamp]](https://example.org/)

The clerk's training manual also contains an inline image (loaded from the web).

![Markdown logo](https://raw.githubusercontent.com/github/explore/main/topics/markdown/markdown.png "Training manual emblem")

[stamp]: data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAEAAAAA0AQAAAAASoQOkAAAB30lEQVR4AQHUASv+AP////AP////AP////AP////AP////AP////AP////AP////AP///wAA////AP///wAA////AP///wAA////AP///wAA////AP//8AAAD///AP//8AAAD///AP//8AAAD///AP//8AAAD///AP////AP////AP////AP////AP////AP////AP////AP////AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP8AD/AP8AD/AP8AD/AP8AD/AP8AD/AP8AD/AP8AD/AP8AD/AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP/w//AP//AAAAAP//AP//AAAAAP//AP//AAAAAP//AP//AAAAAP//AP////AP////AP////AP////AP////AP////AP////AP////AP//8AAAD///AP//8AAAD///AP//8AAAD///AP//8AAAD///AP//8P//D///AP//8P//D///AP//8P//D///AP//8P//D///AP//8AAAD///AP//8AAAD///AP//8AAAD///AP//8AAAD///eVQq5DTDGmMAAAAASUVORK5CYII= "Night clerk's coat-stand stamp"

## Notes in the margin

The previous clerk wrote the 4<sup>th</sup> drawer label on a strip of copper. Someone penciled H<sub>2</sub>O underneath and crossed out <del>leak</del> with red ink. These labels use inline HTML.

<details>
<summary>Lift the flap on envelope seven</summary>
<p>Inside is a single left glove. On its palm someone has written “your other left.”</p>
</details>

<!-- A pencil note for whoever is reading the source: the glove is right-handed. -->

---

## Obsidian extras

### Stocktake

| Object | Last seen | Quantity |
| :----- | :-------: | -------: |
| Brass key | Under the till | 1 |
| Pocket rain | Top shelf | 12 |
| Sign reading “IN \| OUT” | Doorway | 2 |
| **Structural biscuit** | *Holding up shelf* | 1 |

- [x] Weigh the wheelbarrow empty.
- [ ] Weigh it again on Wednesday.
- [ ] Return one umbrella.
  - [x] Locate its owner.
  - [ ] Establish which side they live on.

The till roll reads ~~refund approved~~ ==refund paid in buttons==. The day clerk filed it under #paperwork/weather.

### Ledger links

The umbrella remembers every storm except the one it was bought for. ^umbrella-memory

The porter left a [[#The counter|shortcut to the counter]] and a [[#^umbrella-memory|pointer to the umbrella's testimony]]. Below is that same testimony embedded by block ID.

![[#^umbrella-memory]]

%% The porter would like this remark kept out of Reading view. %%

### Correspondence

> [!note] A postcard from next Thursday
> The weather is fine. Wish you had been here.

> [!question]- What happened to the wheelbarrow?
> It rolled itself to the bus stop. Last seen boarding the 12:03 with exact change.

The till accepted four buttons as legal tender.[^buttons] The porter accepted an IOU written on toast.^[Wholemeal. The jam served as a signature.]

[^buttons]: Two brass, one wooden, and one that the clerk described only as “formerly attached.”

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

At 12:01 the woman came back for her wheelbarrow. “Keep the Tuesday,” she said. “I've already got plans.”
