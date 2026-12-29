# Uneven Nepal: Poverty and Living Standards Atlas

Poverty and living conditions across Nepal's provinces, districts and local levels.

**Website:** https://chara1243.github.io/nepal-nlss-atlas/

## Folders
- `index.html`, `style.css`, `script.js`: the website
- `data/`: processed CSV files
- `images/`: banner and maps
- `analysis/analysis.py`: builds the CSV files from the Excel files
- `analysis/map_atlas.ipynb`: Colab mapping notebook

## Run the analysis
    pip install pandas openpyxl scipy
    python analysis/analysis.py

The raw Excel files and boundary files are not included.

## Sources and limits
Nepal Living Standards Survey IV (2022/23) and municipal poverty estimates (publisher to be confirmed).
The two sources give different poverty totals. One survey period, so no trends.

## Author
[Charan Bhattarai](https://github.com/chara1243)
