# 🛒 Cart Combos: Market Basket Analysis with Power Query

This challenge comes from the Maven Analytics Cart Combos Data Drill and focuses on a classic retail analytics problem: identifying which products customers tend to purchase together. Using one year of grocery store point-of-sale data containing approximately **88,000 line items across 20,000 transactions**, the objective is to uncover the most common product combinations purchased during a single shopping trip.

This type of analysis, often referred to as **Market Basket Analysis**, helps retailers better understand customer purchasing behavior and supports decisions around product placement, cross-selling opportunities, promotional bundles, and inventory planning.

## 🎯 Objective

Identify the **five product pairs most frequently purchased together**.

### Business Rules

- Two products are considered purchased together if they appear in the same transaction.
- A pair must contain two different products.
- Product pairs are unordered, meaning `(Product A, Product B)` is the same as `(Product B, Product A)`.
- Count each pair only once per transaction, regardless of quantity purchased.

---

#  My First Approach

My initial idea was to combine all products belonging to the same transaction into a single row.

At first, this appeared difficult because Power Query's **Group By** menu only exposes standard aggregations such as **Sum**, **Count**, **Min**, and **Max**.

The trick is that after creating the grouping, you can replace the generated aggregation with the `Text.Combine()` function.

## Power Query M Code

```powerquery
let
    Source = Excel.CurrentWorkbook(){[Name="Table1"]}[Content],

    #"Changed Type" = Table.TransformColumnTypes(
        Source,
        {
            {"transaction_id", Int64.Type},
            {"transaction_datetime", type datetime},
            {"register", Int64.Type},
            {"line_item", Int64.Type},
            {"upc", Int64.Type},
            {"product_name", type text},
            {"quantity", Int64.Type},
            {"unit_price", type number}
        }
    ),

    #"Removed Other Columns" =
        Table.SelectColumns(
            #"Changed Type",
            {"product_name", "transaction_id"}
        ),

    #"Reordered Columns" =
        Table.ReorderColumns(
            #"Removed Other Columns",
            {"transaction_id", "product_name"}
        ),

    #"Grouped Rows" =
        Table.Group(
            #"Reordered Columns",
            {"transaction_id"},
            {
                {
                    "Products",
                    each Text.Combine([product_name], ", "),
                    type nullable text
                }
            }
        )
in
    #"Grouped Rows"
```

### Key Expression

```powerquery
each Text.Combine([product_name], ", ")
```

This combines all products from the same transaction into a single text string.

---

# Final Solution


## Step 1: Self Join

Perform a self-join on the transaction table using `transaction_id` to generate all possible product combinations purchased within the same transaction.

This creates a table containing product pairs.

---

## Step 2: Create a Custom Column

To ensure:

- No product is paired with itself.
- `(A, B)` and `(B, A)` are counted only once.

Create the following custom column:

```powerquery
[upc1] > [upc2]
```

This keeps only one version of each product pair.

### Example

✅ (Milk, Bread)

❌ (Bread, Milk)

❌ (Milk, Milk)

---

## Step 3: Filter the Custom Column

Filter the custom column and keep only:

```text
TRUE
```

This removes duplicate pair directions and self-matches.

---

## Step 4: Group and Count

Group by the product pair and count the number of occurrences.

```powerquery
Table.Group(
    PreviousStep,
    {"Product1", "Product2"},
    {{"Count", each Table.RowCount(_), Int64.Type}}
)
```

This returns the total number of transactions in which each pair appears.

---

## Step 5: Sort and Return the Top 5

Sort the results in descending order and keep only the first five rows.

```powerquery
Table.FirstN(
    Table.Sort(
        GroupedPairs,
        {{"Count", Order.Descending}}
    ),
    5
)
```

---

# Key Learning

The most useful discovery from this challenge was realizing that **Power Query's Group By operation is not limited to predefined aggregations**. You can replace them with custom functions such as:

```powerquery
Text.Combine()
```

While that technique was an interesting finding, the most efficient solution for this challenge was:

1. Self-join the transaction table.
2. Generate all product pairs within each transaction.
3. Remove duplicate pair directions using `upc1 > upc2`.
4. Count occurrences of each pair.
5. Sort the results and return the top five combinations.

This approach efficiently identifies the most frequently purchased product pairs while respecting all challenge requirements.
