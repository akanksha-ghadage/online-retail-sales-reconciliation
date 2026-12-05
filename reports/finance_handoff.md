# Finance handoff: investigate 47566B Tea Time Party Bunting

Live version: https://claude.ai/artifact/Gi4PxANoNaA8ZPi8xccvDx (this file is a copy as of 2026-12-05)

## Recommendation

Investigate product **47566B TEA TIME PARTY BUNTING** (United Kingdom). A £3,315.00 credit on cancellation invoice C550456 is booked to 47566B, but the customer bought and was re-billed for **47556B TEA TIME TEA TOWELS**, a code one digit away. If the credit is miscoded, the bunting's net sales are understated by £3,315.00 and the tea towels' are overstated by the same amount.

Company totals do not change. Product-level net sales and the merchandising rankings do: the bunting drops from gross rank 160 to net rank 245, and about 90% of that fall comes from this one line.

## Evidence

Customer 15749 was invoiced on 11 Jan 2011 (540815 and 540818, £22,998.40). On 18 Apr 2011 at 13:08 the full order was cancelled on C550456, then re-invoiced at 13:20 on 550461 at lower prices (£21,535.90). Four of the five credit lines carry the same stock codes as the original sale and the re-bill. The fifth does not:

| Record | Stock code | Qty | Unit price (GBP) | Amount (GBP) |
| --- | --- | --- | --- | --- |
| Sale 540818, 11 Jan 2011 | 47556B Tea towels | 1,300 | 2.55 | 3,315.00 |
| Credit C550456, 18 Apr 2011 | **47566B Party bunting** | -1,300 | 2.55 | -3,315.00 |
| Re-bill 550461, 18 Apr 2011 | 47556B Tea towels | 1,300 | 2.10 | 2,730.00 |

Customer 15749 never bought 47566B in the dataset. Quantity, price and customer all match the tea towel sale.

| Product, full period | Gross (GBP) | Credits (GBP) | Net (GBP) | Credit value ratio | Gross rank | Net rank |
| --- | --- | --- | --- | --- | --- | --- |
| 47566B Party bunting, as booked | 12,926.42 | 3,692.95 | 9,233.47 | 28.6% | 160 | 245 |
| 47566B, if credit recoded | 12,926.42 | 377.95 | 12,548.47 | 2.9% | 160 | 159 |
| 47556B Tea towels, as booked | 6,045.00 | 0.00 | 6,045.00 | 0.0% | 419 | 408 |
| 47556B, if credit recoded | 6,045.00 | 3,315.00 | 2,730.00 | 54.8% | 419 | 827 |

The same re-bill also explains why 21108 FAIRY CAKE FLANNEL falls from rank 104 to 181: its £6,539.40 January line sits in gross twice (original and re-bill) and is removed once by the credit. That move is correct accounting, not an error.

## Invoice records to review

Source row = the row number in Online Retail.xlsx and on the workbook's Lines sheet.

| Invoice | Date | Source rows | Lines | Amount (GBP) | What to confirm |
| --- | --- | --- | --- | --- | --- |
| C550456 | 18 Apr 2011 13:08 | 160143-160147 | 5 | -22,998.40 | Row 160144: was the credit meant for 47556B? |
| 540818 | 11 Jan 2011 12:57 | 52773-52774 | 2 | 7,837.50 | Row 52773 is the tea towel sale being reversed |
| 550461 | 18 Apr 2011 13:20 | 160544-160548 | 5 | 21,535.90 | Row 160545 re-bills tea towels at 2.10 |
| 540815 | 11 Jan 2011 12:55 | 52711-52713 | 3 | 15,160.90 | Rest of the cancelled order (no coding issue) |

The other six credits on 47566B (£377.95 in total) are small customer returns and need no action: C540417, C546191, C546535, C550533, C568879, C569636.

Ask the order system owner to confirm the stock code on C550456 line 2. If it is wrong, post a reclass between 47566B and 47556B. Also confirm the £1,462.50 price reduction on the re-bill was approved.

## Tracing it and what was ruled out

To trace it in Retail_Sales_Reconciliation.xlsx, set the Dashboard to month 2011-04 and country United Kingdom. Credits show £30,539.17, and C550456 makes up £22,998.40 of that. On Lines, filter InvoiceNo = C550456 to see the five rows. The Recon Sample tab lists all 15 lines of the four invoices, with the standard product label pulled in by XLOOKUP.

The two largest credits were reviewed and ruled out, because each is a full reversal within minutes and leaves no product-level distortion:

- 23843 PAPER CRAFT, LITTLE BIRDIE: 581483 / C581484 on 9 Dec 2011, 80,995 units, £168,469.60. This one pair causes most of December 2011's 28.3% credit value ratio, and December is a partial month (1 to 9 Dec).
- 23166 MEDIUM CERAMIC TOP STORAGE JAR: 541431 / C541433 on 18 Jan 2011, 74,215 units, £77,183.60.

Full-period figures: gross £10,247,219.32, credits £475,901.16, net £9,771,318.16, credit value ratio 4.6% (3.1% for complete months only). Excel and SQL agree to the penny in all 13 months.
