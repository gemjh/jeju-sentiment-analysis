from tqdm import tqdm
#!pip install pyautogui
import time
import openpyxl
import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import urllib.request 
from urllib.request import urlopen
from urllib.parse import urljoin
import selenium
from selenium import webdriver
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.common.exceptions import NoSuchElementException
from bs4 import BeautifulSoup