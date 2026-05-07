from html import escape
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED


OUT = Path("DS_Practicals_1_to_6_Viva_QA.docx")


def t(text):
    return escape(str(text), quote=False)


def p(text="", style=None, bold=False, italic=False, code=False, color=None):
    p_style = f'<w:pStyle w:val="{style}"/>' if style else ""
    spacing = '<w:spacing w:after="120" w:line="276" w:lineRule="auto"/>'
    jc = ""
    ppr = f"<w:pPr>{p_style}{spacing}{jc}</w:pPr>"
    rpr_parts = []
    if bold:
        rpr_parts.append("<w:b/>")
    if italic:
        rpr_parts.append("<w:i/>")
    if code:
        rpr_parts.append('<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>')
        rpr_parts.append('<w:sz w:val="19"/>')
    if color:
        rpr_parts.append(f'<w:color w:val="{color}"/>')
    rpr = f"<w:rPr>{''.join(rpr_parts)}</w:rPr>" if rpr_parts else ""
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{t(text)}</w:t></w:r></w:p>'


def code_block(code):
    rows = []
    for line in code.strip("\n").splitlines():
        rows.append(
            '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>'
            '<w:sz w:val="18"/></w:rPr>'
            f'<w:t xml:space="preserve">{t(line)}</w:t></w:r></w:p>'
        )
    return (
        '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/>'
        '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:left w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:bottom w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:right w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="E5E7EB"/>'
        '<w:insideV w:val="nil"/></w:tblBorders>'
        '<w:tblCellMar><w:top w:w="120" w:type="dxa"/><w:left w:w="140" w:type="dxa"/>'
        '<w:bottom w:w="120" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tblCellMar>'
        '</w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>'
        '<w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/>'
        '<w:shd w:fill="F6F8FA"/></w:tcPr>'
        + "".join(rows)
        + '</w:tc></w:tr></w:tbl>'
    )


def formula_table(rows):
    xml = [
        '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/>'
        '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:left w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:bottom w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:right w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="D0D7DE"/>'
        '<w:insideV w:val="single" w:sz="4" w:color="D0D7DE"/></w:tblBorders>'
        '<w:tblCellMar><w:top w:w="100" w:type="dxa"/><w:left w:w="120" w:type="dxa"/>'
        '<w:bottom w:w="100" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>'
        '</w:tblPr><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="6860"/></w:tblGrid>'
    ]
    for i, (name, meaning) in enumerate(rows):
        shade = '<w:shd w:fill="EEF2F7"/>' if i == 0 else ""
        xml.append(
            '<w:tr><w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/>'
            f'{shade}</w:tcPr>{p(name, bold=i == 0)}</w:tc>'
            '<w:tc><w:tcPr><w:tcW w:w="6860" w:type="dxa"/>'
            f'{shade}</w:tcPr>{p(meaning, bold=i == 0)}</w:tc></w:tr>'
        )
    xml.append("</w:tbl>")
    return "".join(xml)


sections = [
    {
        "title": "Practical 1: Data Wrangling I - Titanic Dataset",
        "aim": "Load Titanic data, inspect rows, check missing values, understand data types, and view basic statistics.",
        "code": """
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

df = pd.read_csv("Titanic-Dataset.csv")
print(df.head())
print(df.tail())
print(df.isnull().sum())
print(df.describe())
print(df.shape)
print(df.dtypes)

plt.hist(df["Age"].dropna(), bins=20)
plt.xlabel("Age")
plt.ylabel("Count")
plt.show()
""",
        "methods": [
            ("read_csv()", "Reads a CSV file and converts it into a pandas DataFrame."),
            ("head() / tail()", "Shows first or last rows. Useful for quickly checking the dataset."),
            ("isnull().sum()", "Counts missing values column-wise."),
            ("describe()", "Gives count, mean, standard deviation, minimum, quartiles, and maximum for numeric columns."),
            ("shape", "Returns number of rows and columns."),
            ("dtypes", "Shows datatype of each column."),
            ("hist()", "Draws a histogram to see distribution of a numeric column."),
        ],
        "qa": [
            ("What is data wrangling?", "Data wrangling means cleaning, checking, and preparing raw data before analysis."),
            ("Why do we check missing values?", "Missing values can give wrong results, so we find them before analysis or modeling."),
            ("Why use dropna() before histogram?", "A histogram needs numeric values. dropna() removes missing Age values temporarily."),
            ("What does describe() tell us?", "It gives quick statistical summary like mean, min, max, and standard deviation."),
            ("What is the use of df.dtypes?", "It helps us know whether a column is integer, float, object/string, etc."),
        ],
    },
    {
        "title": "Practical 2: Data Wrangling II - Academic Performance",
        "aim": "Create student data, detect missing values, replace missing values, and handle outliers.",
        "code": """
import pandas as pd
import numpy as np

data = {
    "Student ID": [1, 2, 3, 4, 5],
    "Age": [18, 20, np.nan, 19, 22],
    "Gender": ["Male", "Female", "Female", "Male", "Male"],
    "Exam Score": [90, 85, 75, 95, 65],
    "Study Hours": [4, 6, 8, np.nan, 5],
    "Attendance Percentage": [80, 95, 85, 70, 60]
}

df = pd.DataFrame(data)
print(df.info())
print(df.isnull().sum())

df["Age"] = df["Age"].fillna(df["Age"].mean())
df["Study Hours"] = df["Study Hours"].fillna(df["Study Hours"].mean())

lower_bound = 65
upper_bound = 95
df["Exam Score"] = np.where(df["Exam Score"] < lower_bound, lower_bound, df["Exam Score"])
df["Exam Score"] = np.where(df["Exam Score"] > upper_bound, upper_bound, df["Exam Score"])
""",
        "methods": [
            ("DataFrame()", "Creates a table-like pandas object from dictionary/list data."),
            ("info()", "Shows column names, non-null count, and datatype."),
            ("fillna()", "Replaces missing values with a chosen value such as mean, median, or mode."),
            ("mean()", "Calculates average value of a numeric column."),
            ("value_counts()", "Counts how many times each value appears."),
            ("np.where()", "Applies conditional replacement. It works like: if condition true, use this value, else use another value."),
        ],
        "qa": [
            ("What is missing value imputation?", "It means replacing missing values with suitable values like mean, median, or mode."),
            ("Why use mean for Age and Study Hours?", "Because both are numeric columns and mean gives a simple average estimate."),
            ("What is an outlier?", "An outlier is a value that is very different from most other values."),
            ("What is capping?", "Capping means limiting values below or above fixed boundaries."),
            ("Why is data cleaning important?", "Clean data improves accuracy and avoids misleading analysis."),
        ],
    },
    {
        "title": "Practical 3: Descriptive Statistics - Iris Dataset",
        "aim": "Calculate summary statistics and grouped statistics for Iris flower data.",
        "code": """
import pandas as pd

df = pd.read_csv("Iris.csv")
print(df.head())
print(df.shape)
print(df.isnull().sum())
print(df.describe())

grouped_stats = df.groupby("Species")["SepalLengthCm"].agg(
    ["mean", "median", "min", "max", "std"]
)
print(grouped_stats)

setosa_stats = df[df["Species"] == "Iris-setosa"].describe()
print(setosa_stats)
""",
        "methods": [
            ("groupby()", "Groups rows based on a column value, such as Species."),
            ("agg()", "Applies multiple statistical functions at once."),
            ("mean", "Average value."),
            ("median", "Middle value after sorting."),
            ("std", "Standard deviation. It shows spread of data."),
            ("filtering", "df[df['Species'] == 'Iris-setosa'] selects only setosa rows."),
        ],
        "qa": [
            ("What is descriptive statistics?", "It summarizes data using values like mean, median, minimum, maximum, and standard deviation."),
            ("Why group by Species?", "Different Iris species have different measurements, so grouped stats compare them separately."),
            ("Mean vs median?", "Mean is average. Median is middle value and is less affected by outliers."),
            ("What does standard deviation show?", "It shows how much values vary from the mean."),
            ("Why use describe()?", "It quickly gives important numeric summary of the dataset."),
        ],
    },
    {
        "title": "Practical 4: Data Analytics I - Linear Regression",
        "aim": "Use Boston Housing data to predict house price using linear regression and evaluate it with MSE and R2 score.",
        "code": """
import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_squared_error, r2_score

df = pd.read_csv("BostonHousing.csv")
df = df.dropna()

X = df.drop("medv", axis=1)
y = df["medv"]

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, random_state=42
)

model = LinearRegression()
model.fit(X_train, y_train)

y_pred = model.predict(X_test)

print("MSE:", mean_squared_error(y_test, y_pred))
print("R2 Score:", r2_score(y_test, y_pred))
""",
        "methods": [
            ("LinearRegression()", "Creates a regression model that learns a straight-line relationship between input features and output."),
            ("drop('medv', axis=1)", "Removes target column from input features."),
            ("train_test_split()", "Splits data into training and testing parts."),
            ("fit()", "Trains the model using training data."),
            ("predict()", "Predicts output for new/test data."),
            ("mean_squared_error()", "Calculates average squared difference between actual and predicted values."),
            ("r2_score()", "Shows how well the model explains variation in target value."),
        ],
        "qa": [
            ("What is linear regression?", "It is a supervised learning algorithm used to predict continuous numeric values."),
            ("What is target variable here?", "medv, because it represents house price/value to be predicted."),
            ("Why split data?", "Training data teaches the model. Testing data checks performance on unseen data."),
            ("What is MSE?", "Mean Squared Error. Lower MSE means better predictions."),
            ("What is R2 score?", "It shows model goodness. Near 1 is better, near 0 is weak."),
        ],
    },
    {
        "title": "Practical 5: Data Analytics II - Logistic Regression",
        "aim": "Classify whether a user purchased or not using Social Network Ads data and calculate classification metrics.",
        "code": """
import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import confusion_matrix, accuracy_score, precision_score, recall_score

df = pd.read_csv("Social_Network_Ads.csv")
X = df[["Age", "EstimatedSalary"]]
y = df["Purchased"]

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, random_state=42
)

model = LogisticRegression()
model.fit(X_train, y_train)

y_pred = model.predict(X_test)
cm = confusion_matrix(y_test, y_pred)
TN, FP, FN, TP = cm.ravel()

accuracy = accuracy_score(y_test, y_pred)
error_rate = 1 - accuracy
precision = precision_score(y_test, y_pred)
recall = recall_score(y_test, y_pred)
""",
        "methods": [
            ("LogisticRegression()", "Creates a classification model for binary output such as 0/1."),
            ("confusion_matrix()", "Shows correct and wrong predictions in matrix form."),
            ("ravel()", "Converts 2D matrix into 1D values so TN, FP, FN, TP can be assigned easily."),
            ("accuracy_score()", "Measures total correct predictions."),
            ("precision_score()", "Measures how many predicted positives were actually positive."),
            ("recall_score()", "Measures how many actual positives were correctly found."),
        ],
        "qa": [
            ("What is logistic regression?", "It is a supervised classification algorithm used when output is categorical, usually 0 or 1."),
            ("Why not use linear regression here?", "Because Purchased is a class label, not a continuous value."),
            ("What is confusion matrix?", "It is a table showing TP, TN, FP, and FN."),
            ("What are TP, FP, TN, FN?", "TP: correctly predicted purchased. TN: correctly predicted not purchased. FP: wrongly predicted purchased. FN: wrongly predicted not purchased."),
            ("Accuracy formula?", "Accuracy = (TP + TN) / (TP + TN + FP + FN)."),
            ("Precision formula?", "Precision = TP / (TP + FP)."),
            ("Recall formula?", "Recall = TP / (TP + FN)."),
        ],
    },
    {
        "title": "Practical 6: Data Analytics III - Naive Bayes",
        "aim": "Classify Iris species using Gaussian Naive Bayes and calculate confusion matrix, accuracy, precision, recall, and error rate.",
        "code": """
import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import GaussianNB
from sklearn.metrics import confusion_matrix, accuracy_score, precision_score, recall_score

df = pd.read_csv("Iris.csv")
X = df.iloc[:, :-1]
y = df.iloc[:, -1]

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.2, random_state=42
)

model = GaussianNB()
model.fit(X_train, y_train)

y_pred = model.predict(X_test)

cm = confusion_matrix(y_test, y_pred)
accuracy = accuracy_score(y_test, y_pred)
precision = precision_score(y_test, y_pred, average="weighted")
recall = recall_score(y_test, y_pred, average="weighted")
error_rate = 1 - accuracy
""",
        "methods": [
            ("GaussianNB()", "Naive Bayes classifier used when feature values are continuous and assumed normally distributed."),
            ("iloc[:, :-1]", "Selects all rows and all columns except the last column as features."),
            ("iloc[:, -1]", "Selects the last column as target/class label."),
            ("average='weighted'", "Calculates metric for multiple classes by considering support/count of each class."),
            ("confusion_matrix()", "For multi-class classification, it shows correct and wrong predictions for each class."),
        ],
        "qa": [
            ("What is Naive Bayes?", "It is a classification algorithm based on Bayes theorem."),
            ("Why is it called naive?", "It assumes all features are independent of each other."),
            ("What is Gaussian Naive Bayes?", "It assumes numeric features follow a normal distribution."),
            ("Why use weighted precision and recall for Iris?", "Iris has more than two classes, so weighted average combines class-wise scores."),
            ("What is class label in Iris?", "Species is the class label to be predicted."),
        ],
    },
]

metric_rows = [
    ("Term / Formula", "Easy meaning"),
    ("TP", "True Positive: model predicted positive and actual value is positive."),
    ("TN", "True Negative: model predicted negative and actual value is negative."),
    ("FP", "False Positive: model predicted positive but actual value is negative."),
    ("FN", "False Negative: model predicted negative but actual value is positive."),
    ("Accuracy", "(TP + TN) / Total. Overall correct predictions."),
    ("Error Rate", "1 - Accuracy. Overall wrong predictions."),
    ("Precision", "TP / (TP + FP). Correctness of positive predictions."),
    ("Recall", "TP / (TP + FN). Ability to find actual positives."),
    ("MSE", "Average squared prediction error for regression. Lower is better."),
    ("R2 Score", "Regression performance score. Closer to 1 is better."),
]

parts = []
parts.append(p("Data Science Practicals 1 to 6", style="Title"))
parts.append(p("Viva Questions with Easy Answers, Method Explanation, and Sample Code", style="Subtitle"))
parts.append(p("Prepared from your notebooks in D:\\Projects\\DS\\Practicals.", italic=True, color="555555"))
parts.append(p("How to study this document", style="Heading1"))
parts.append(p("For each practical, first read the aim, then understand the sample code, then revise the method explanation, and finally practice the viva questions aloud."))
parts.append(p("Common Metrics and Formulas", style="Heading1"))
parts.append(formula_table(metric_rows))

for section in sections:
    parts.append(p(section["title"], style="Heading1"))
    parts.append(p("Aim", style="Heading2"))
    parts.append(p(section["aim"]))
    parts.append(p("Sample Code", style="Heading2"))
    parts.append(code_block(section["code"]))
    parts.append(p("Method Explanation", style="Heading2"))
    for name, meaning in section["methods"]:
        parts.append(p(f"{name}: {meaning}"))
    parts.append(p("Viva Questions and Easy Answers", style="Heading2"))
    for idx, (q, a) in enumerate(section["qa"], 1):
        parts.append(p(f"Q{idx}. {q}", bold=True))
        parts.append(p(f"Answer: {a}"))

parts.append(p("Quick Last-Minute Revision", style="Heading1"))
quick = [
    ("Data wrangling", "Clean and prepare data."),
    ("Feature X", "Input columns used for prediction."),
    ("Target y", "Output column to predict."),
    ("Classification", "Predicts category/class."),
    ("Regression", "Predicts continuous number."),
    ("fit()", "Train model."),
    ("predict()", "Generate prediction."),
    ("random_state", "Keeps split reproducible."),
    ("test_size=0.2", "20 percent data for testing."),
]
parts.append(formula_table([("Concept", "Meaning")] + quick))

document_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
 xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:w10="urn:schemas-microsoft-com:office:word"
 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
 xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
 xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk"
 xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"
 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
 mc:Ignorable="w14 wp14">
 <w:body>
 {''.join(parts)}
 <w:sectPr>
  <w:pgSz w:w="12240" w:h="15840"/>
  <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
 </w:sectPr>
 </w:body>
</w:document>'''

styles_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
 <w:docDefaults>
  <w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
 </w:docDefaults>
 <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
  <w:name w:val="Normal"/><w:qFormat/>
  <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr>
 </w:style>
 <w:style w:type="paragraph" w:styleId="Title">
  <w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/>
  <w:pPr><w:spacing w:after="180"/></w:pPr>
  <w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="44"/></w:rPr>
 </w:style>
 <w:style w:type="paragraph" w:styleId="Subtitle">
  <w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/>
  <w:rPr><w:color w:val="555555"/><w:sz w:val="25"/></w:rPr>
 </w:style>
 <w:style w:type="paragraph" w:styleId="Heading1">
  <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
  <w:pPr><w:keepNext/><w:spacing w:before="280" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
  <w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="32"/></w:rPr>
 </w:style>
 <w:style w:type="paragraph" w:styleId="Heading2">
  <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
  <w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>
  <w:rPr><w:b/><w:color w:val="2F5597"/><w:sz w:val="28"/></w:rPr>
 </w:style>
</w:styles>'''

content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
 <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
 <Default Extension="xml" ContentType="application/xml"/>
 <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
 <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>'''

rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
 <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''

doc_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
 <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''

with ZipFile(OUT, "w", ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", rels)
    z.writestr("word/_rels/document.xml.rels", doc_rels)
    z.writestr("word/document.xml", document_xml)
    z.writestr("word/styles.xml", styles_xml)

print(OUT.resolve())
