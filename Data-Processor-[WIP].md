# The Data Processor

The Data Processor is the most important part of each VSD. It takes raw match data, organizes it, and stores it in an easily-viewable format for analysis. Without it, the VSD would practically be useless.

The data processor found in VSD19 and VSD20, DP19, is made up of two components: the formula block and the processor macro. The data processor in VSD18, on the other hand, consists solely of a series of formula blocks.

***

## The Processor Formula

The table cells in the processor sheet of each VSD contain a variation of this formula, one you may or may not have seen before:

`{=IFERROR(IF(INDEX(RawData,SMALL(IF(RawTeams=$A$1,ROW(RawTeams)),COLUMN(A:A))-$X$1,ROW(2:2))="","0",INDEX(RawData,SMALL(IF(RawTeams=$A$2,ROW(RawTeams)),COLUMN(A:A))-$X$1,ROW(2:2))),"--")}`

Now, this may look like a heap of gibberish nonsense, but trust me, everything in it serves a purpose. Let's break it down piece-by-piece to see how it works:

Notice that the formula is wrapped in curly brackets or braces `{}`. This designates it as an ***array formula***. An array formula, like the name implies, accepts an array of values as inputs and/or returns an array of values as its output.  
To designate a formula as an array formula, hit `Ctrl+Shift+Enter` (or your operating system's equivalent) once you've entered it. This will automatically add braces `{}` around your formula.  
**Please note the braces denoting an array formula can not be added manually, and that they will be removed if you edit the formula again.**

### The Core Formula

Now, let's look at the contents of the formula itself. Notice that this formula is just another smaller formula wrapped in an `IFERROR` function. We can ignore the `IFERROR` function for now, leaving us with the following formula:

`{=IF(INDEX(RawData,SMALL(IF(RawTeams=$A$2,ROW(RawTeams)),COLUMN(A:A))-$X$1,ROW(2:2))="","0",INDEX(RawData,SMALL(IF(RawTeams=$A$2,ROW(RawTeams)),COLUMN(A:A))-$X$1,ROW(2:2)))}`

Now, notice that this smaller formula is made up of two copies of a smaller inner formula wrapped in an `IF` function. We can ignore the `IF` function for the time being, and instead focus on one copy of the inner formula. This leaves us with the core of the processor formula, the formula which does most of the work in the VSD:

`{=INDEX(RawData,SMALL(IF(RawTeams=$A$2,ROW(RawTeams)),COLUMN(A:A))-$X$1,ROW(2:2))}`

Breaking this core formula down gives us the following:

```vb
{=INDEX(                                                                            )}
        RawData, SMALL(                                             )-$X$1, ROW(2:2)
                       IF(RawTeams=$A$2, ROW(RawTeams)), COLUMN(A:A)
```

To fully make sense of this formula, I'll need to give context for some of the terms in it:

- **`RawData`** = `INPUT!$A$3:$AC$10370`: A range containing all the data in the INPUT sheet
- **`RawTeams`** = `INPUT!$A$3:$A$10002`: A range containing all the team numbers entered into the INPUT sheet
- **`$A$2`** = `DP19!$A$2`: A cell containing the number of the team whose data is being processed
- **`$X$1`** = `DP19!$X$1`: A cell containing a constant which aligns data to the correct cells
- **`ROW()`** and **`COLUMN()`**: Dynamic values which change based on the row/column an instance of the processor formula is located in

Now that those terms have been put into context, we can take a look at how this formula actually works!

- `INDEX(range, row, column)` returns a value at a specific row and column within a range. In this case, it returns a value in `RawData` (the range) at a dynamically-determined column (`ROW()`) and a row determined by...
  - `SMALL(array, k)`, which returns the `k`-th smallest value in an array. Here, it is being fed...
    - `IF(RawTeams=$A$2, ROW(RawTeams))`, an if statement which checks if the team number of the team that is being processed (`$A$2`)matches a team number in `RawTeams`. Since the processor formula is an array formula, *the entire `RawTeams` array* is fed into this statement, which checks every team number entry in the array to see if it matches the team number in cell `A2`. If an entry is a match, that entry's row is returned (`ROW(RawTeams)`).
  - Then, of the matches from the if statement, the `k`-th smallest (with `k` being determined by the dynamic value `COLUMN()`) is returned. Since all the matches will have the same team number (`$A$2`), this effectively returns the `k`-th instance of that number in `RawTeams`. If there are no matches, the `SMALL` function will throw an error.
- As long as no error is thrown, the output from the `SMALL` function will be subtracted by the shift constant (`$X$1`), and the resulting output will be the row fed into the `INDEX` function, which will return one piece of data from the `INPUT` sheet.

And that's the core processor formula! As complex as it may look, it's not too tough to see what it does once you break it down.

### The Formula Wrapper

Now, remember those `IF` and `IFERROR` functions we ignored before? Let's step back and take a look at them in the full processor formula:  
(For simplicity's sake, I'll substitute the core formula with `<<CORE>>`)

```vb
{=IFERROR(                              ), "--")}
          IF(<<CORE>>)="", "0", <<CORE>>
```

These two functions form the wrapper for the core formula. With the core formula out of the way, it's much easier to see what they do!

- `IFERROR(formula, return)` checks if any errors have been thrown by the formula passed into it, and returns the value specified in `return` if so. In this case, it's checking if `SMALL` (from the core formula) has thrown an error of if any other unexpected behaviour has taken place inside the core formula, and returning a "--" if so.
- `IF(<<CORE>>)=""` checks if there was no data inputted into a certain cell (or, in other words, the core formula returned a blank cell). If so, it changes the value returned by the core formula to a "0" to avoid any potentially ambiguous behaviour when it is handled by the analysis formulas in other sheets.

The wrapper formed by these functions completes the processor formula, allowing it to process data much more smoothly.

### The Formula Block

The Data Processor is made up of multiple instances of the processor formula above, creating what I will call a ***formula block***.  
When processing data, the entire formula block is activated, running the processor formula multiple times with different dynamic values (as determined by each formula's position within the formula block). Each instance of the processor formula returns a different data point, contributing to the formula block's output of an entire team's processed data. This output is then fed into the `Storage` sheet by the data processing macro.

## The Processor Macro

The Processor macro is a simple macro which iterates through each team in the team list, processing and copying data to `Storage` for each team at the event.

[TBA]

## Other Stuff

### Feeds

[TBA]

## Conclusion

So that's the breakdown of the VSD's processor! I hope you learned something about what it does and how it works, and now have some new knowledge about formulas and macros that you can apply to other spreadsheets!