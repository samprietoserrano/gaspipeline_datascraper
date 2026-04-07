This project is a data scraper of energy data reported by the Tennessee Gas Pipeline Company LLC. The scaper visits two webpages, collecting the “Best Available” data for the past 7 days of both "point" capacity and "segment" capacity. The scraped data is saved in a local SQL database which can then be queried into dataframes and exported. 

To use the scraper, simply follow the steps below:

1. Make sure Chrome is installed as a browser, as the scaper requieres it for `webdriver-manager` to work. 
2. Run the setup script to create a virtual environment and installs dependencies. 
```
bash setup.sh # (Mac/Linux) 
# or bash setup.bat (Windows)
```
3. Activate the venv and run the scraper.

There is a prefilled db file with a sample run's data already stored for easy or test queries. 
