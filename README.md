# Install pyOpenVBA
https://github.com/WilliamSmithEdward/pyOpenVBA
>pip install pyOpenVBA<br>
python -m pyopenvba --help

# Extract all modules from file:
>python -m pyopenvba pull .\Library.xlsm .\ct

# Push all modules in folder to file:
>python -m pyopenvba push .\ct .\Library.xlsm