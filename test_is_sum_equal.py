# conftest.py
import pandas.core.common as pcc

# pyspark.pandas.groupby imports this private symbol; some pandas builds don't have it
if not hasattr(pcc, "_builtin_table"):
    pcc._builtin_table = {}
import sys
import os
from io import StringIO
import pytest
#from pyspark.testing import assertDataFrameEqual
from databricks.connect import DatabricksSession
from pathlib import Path
from pyspark.sql import DataFrame
import pandas as pd
from pyspark.sql.functions import col, lit,round
from pyspark.sql.types import StructType, StructField, IntegerType
import re
from typing import List
from threading import Timer
from decimal import Decimal
from datetime import datetime
from pyspark.sql import DataFrame
from delta.tables import DeltaTable
import os, time, yaml, json, logging
from pyspark.sql.window import Window
from datetime import datetime, timedelta , date
from dateutil.parser import parse as date_parse
from dateutil.relativedelta import relativedelta
from pyspark.sql.connect.session import SparkSession
from pyspark.testing.utils import assertDataFrameEqual, assertSchemaEqual
from pyspark.sql.types import StructType, StructField, StringType, DateType, LongType \
, DecimalType, TimestampType
from pyspark.sql.functions import col, count, length , expr, when, length, lpad, concat, lit, upper \
, concat_ws, trim, current_timestamp, sha2, to_date, lower, coalesce, row_number, year, month, dayofmonth, split, lag, avg, when, col, lit, isnull


# Add the parent directory of notebook1.py to the Python path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from dbk_validation_functions import is_sum_equal

@pytest.fixture(scope="module")
def spark():
    """
    Fixture to create a Databricks session for testing.

    Returns:
        SparkSession: A Databricks Spark session.
    """
    spark = DatabricksSession.builder.getOrCreate()
    yield spark
    spark.stop()

def assertDataFrameNotEqual(df1, df2):
    try:
        assertDataFrameEqual(df1, df2)
    except AssertionError:
        #return  "DataFrames are not equal"
        raise AssertionError("DataFrames are not equal")



def get_data_from_file(spark, file_name):
    sources = Path(os.getenv("BUILD_SOURCESDIRECTORY", Path.cwd()))
    workspace_path = os.getenv("WORKSPACE_PATH", "")
    base_folder = sources / workspace_path

    # Try direct path first
    csv_path = base_folder / file_name
    if not csv_path.exists():
        # Fallback: search for the file in the repo
        matches = list(sources.rglob(file_name))
        if matches:
            csv_path = matches[0]
            print(f"DEBUG: Found file via search at {csv_path}")
        else:
            raise FileNotFoundError(f"File {file_name} not found under {sources}")

    pandas_df = pd.read_csv(csv_path)
    return spark.createDataFrame(pandas_df)



def test_is_sum_equal_failure(spark):
    """
    Test case designed to fail for sum is not equal.

    Args:
        spark (SparkSession): The Spark session fixture.
    """
    file_name_in = "is_sum_equal_input.csv"
    file_name_out = "is_sum_equal_ouput.csv"
    input_df = get_data_from_file(spark, file_name_in)
    expected_df = get_data_from_file(spark, file_name_out).na.replace("", None)
    result_df = is_sum_equal(input_df).na.replace("", None)
    print('result')
    result_df.show()
    print('expected')
    expected_df.show()
    #assert expected_df.collect() == result_df.collect()
    assertDataFrameEqual(result_df, expected_df, rtol=1e-12, atol=1e-12)
    #assertDataFrameNotEqual(result_df, expected_df)
    #expected_data = [(1, ""), (2, ""), ("not_a_number", "Column1 must be a whole no")]
    #expected_df = spark.createDataFrame(expected_data, ["Column1", "is_valid_format_wn_value"])
    #assert result_df.collect() == expected_df.collect()
print("test")
