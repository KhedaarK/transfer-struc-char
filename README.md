python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type all --output "complete_structure.pptx"

python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type jurisdiction --filter "Mexico" --output "mexico_structure.pptx"

python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type business --filter "Business A" --output "business_a_structure.pptx"

python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type combined --jurisdiction "Mexico" --business "Business A" --output "mexico_business_a.pptx"

python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type entity --entity "Entity 351" --direction both --us-tax-shapes --output "entity351_complete.pptx"

python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type entity --entity "Entity 351" --direction up --us-tax-shapes --output "entity351_ownership_up.pptx"

python excel_to_pptx.py "Org Chart  fictitious names 1.xlsx" --chart-type entity --entity "Entity 351" --direction down --us-tax-shapes --output "entity351_owns.pptx"


needs to be cleaned

3/5 needs to be transferred now

Completed to finishing line 28 / last bit of import statements -- 3/5 8 AM

khedaar - testing 3/15
