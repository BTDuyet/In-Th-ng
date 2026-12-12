"""Carton Prepress Automation Engine
Package: src
"""

__version__ = "2.5.0"

from src.models import CartonPlateOrder, BoxType, ComputedLayout
from src.sql_parser import parse_sql_file, is_sql_file_with_orders, fetch_orders_from_sql_server
from src.gui_app import CartonApp, launch_gui
