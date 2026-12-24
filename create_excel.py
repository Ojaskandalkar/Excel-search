"""Creates the 5-sheet, 10-column sample Excel workbook (enterprise_applications.xlsx)."""

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADERS = [
    "App ID",
    "Tower",
    "Application Name",
    "Product Owner",
    "Project Manager",
    "Tech Lead",
    "Department",
    "Environment",
    "Tech Stack",
    "Status",
]

SHEETS_DATA = {
    "Pulse": [
        ["PLS-001", "Pulse", "Pulse Customer Portal", "Ananya Sharma", "Vikram Deshmukh", "Karthik Rao", "Digital Banking", "Production", "React / FastAPI / PostgreSQL", "Active"],
        ["PLS-002", "Pulse", "Pulse Mobile App", "Ananya Sharma", "Vikram Deshmukh", "Sneha Patil", "Digital Banking", "Production", "Flutter / Python / Redis", "Active"],
        ["PLS-003", "Pulse", "Pulse Billing Engine", "Rohan Kulkarni", "Priya Nair", "Deepak Verma", "Payments", "Production", "Java / Spring Boot / Oracle", "Active"],
        ["PLS-004", "Pulse", "Pulse Notification Hub", "Rohan Kulkarni", "Priya Nair", "Arjun Menon", "Customer Comms", "Production", "Node.js / Kafka / MongoDB", "Active"],
        ["PLS-005", "Pulse", "Pulse Loyalty Rewards", "Meera Iyer", "Siddharth Joshi", "Neha Kapoor", "Marketing Tech", "UAT", "Python / Django / PostgreSQL", "In Migration"],
        ["PLS-006", "Pulse", "Pulse Feedback Studio", "Ananya Sharma", "Siddharth Joshi", "Karthik Rao", "Customer Experience", "Staging", "Vue.js / FastAPI / SQLite", "Maintenance"],
    ],
    "Horizon": [
        ["HRZ-001", "Horizon", "Horizon Core Ledger", "Rajesh Khanna", "Kavita Reddy", "Manish Tiwari", "Finance & Treasury", "Production", "Java / Spring Boot / DB2", "Active"],
        ["HRZ-002", "Horizon", "Horizon ERP Suite", "Rajesh Khanna", "Kavita Reddy", "Suresh Babu", "Enterprise Ops", "Production", "SAP ABAP / HANA", "Active"],
        ["HRZ-003", "Horizon", "Horizon Payroll Manager", "Divya Krishnan", "Amitabh Sen", "Pooja Malhotra", "Human Resources", "Production", ".NET Core / SQL Server", "Active"],
        ["HRZ-004", "Horizon", "Horizon Procurement Desk", "Divya Krishnan", "Amitabh Sen", "Nikhil Bansal", "Supply Chain", "Production", "Angular / Java / PostgreSQL", "Active"],
        ["HRZ-005", "Horizon", "Horizon Expense Tracker", "Farhan Ali", "Swati Kulkarni", "Pooja Malhotra", "Finance & Treasury", "UAT", "React / Node.js / PostgreSQL", "In Migration"],
        ["HRZ-006", "Horizon", "Horizon Asset Registry", "Farhan Ali", "Swati Kulkarni", "Manish Tiwari", "Enterprise Ops", "Production", "Python / FastAPI / MySQL", "Maintenance"],
    ],
    "Vertex": [
        ["VTX-001", "Vertex", "Vertex Data Lakehouse", "Nandini Rao", "Gaurav Mehta", "Abhishek Jain", "Data Engineering", "Production", "PySpark / Databricks / Delta Lake", "Active"],
        ["VTX-002", "Vertex", "Vertex Executive BI", "Nandini Rao", "Gaurav Mehta", "Ritu Choudhary", "Business Intelligence", "Production", "Power BI / SQL Server / Python", "Active"],
        ["VTX-003", "Vertex", "Vertex Fraud Scoring", "Kiran Bhatia", "Sanjay Gupta", "Varun Saxena", "Risk Analytics", "Production", "Python / Scikit-Learn / FastAPI", "Active"],
        ["VTX-004", "Vertex", "Vertex ETL Orchestrator", "Kiran Bhatia", "Sanjay Gupta", "Abhishek Jain", "Data Engineering", "Production", "Apache Airflow / Python / Postgres", "Active"],
        ["VTX-005", "Vertex", "Vertex Customer 360", "Shruti Hegde", "Tarun Kapoor", "Ritu Choudhary", "Marketing Analytics", "Staging", "Snowflake / dbt / Python", "In Migration"],
        ["VTX-006", "Vertex", "Vertex Regulatory Reports", "Shruti Hegde", "Tarun Kapoor", "Varun Saxena", "Compliance Analytics", "Production", "Python / Pandas / Oracle", "Active"],
    ],
    "Aegis": [
        ["AGS-001", "Aegis", "Aegis Identity Vault", "Vikrant Singh", "Pallavi Joshi", "Harsh Vardhan", "IAM & Security", "Production", "Keycloak / Java / PostgreSQL", "Active"],
        ["AGS-002", "Aegis", "Aegis SIEM Sentinel", "Vikrant Singh", "Pallavi Joshi", "Tanvi Deshpande", "SOC Operations", "Production", "Elastic Stack / Python / Kafka", "Active"],
        ["AGS-003", "Aegis", "Aegis Vulnerability Scanner", "Ishaan Chatterjee", "Meenakshi Sundaram", "Rohit Agarwal", "AppSec", "Production", "Go / Python / PostgreSQL", "Active"],
        ["AGS-004", "Aegis", "Aegis Audit Trail", "Ishaan Chatterjee", "Meenakshi Sundaram", "Tanvi Deshpande", "Governance & Risk", "Production", "Java / Spring Boot / MongoDB", "Active"],
        ["AGS-005", "Aegis", "Aegis Secrets Manager", "Neha Srivastava", "Prakash Menon", "Harsh Vardhan", "IAM & Security", "Production", "HashiCorp Vault / Go / Consul", "Active"],
        ["AGS-006", "Aegis", "Aegis Legacy Firewall Console", "Neha Srivastava", "Prakash Menon", "Rohit Agarwal", "Network Security", "Staging", "Python / Flask / SQLite", "Decommissioning"],
    ],
    "Nimbus": [
        ["NMB-001", "Nimbus", "Nimbus CI/CD Hub", "Pranav Kulkarni", "Deepa Krishnan", "Vivek Sharma", "Platform Engineering", "Production", "Jenkins / Docker / Kubernetes", "Active"],
        ["NMB-002", "Nimbus", "Nimbus Container Mesh", "Pranav Kulkarni", "Deepa Krishnan", "Aishwarya Nair", "Cloud Infrastructure", "Production", "Kubernetes / Istio / Go", "Active"],
        ["NMB-003", "Nimbus", "Nimbus Observability Suite", "Aditi Verma", "Rakesh Pillai", "Kunal Joshi", "Site Reliability", "Production", "Prometheus / Grafana / OpenTelemetry", "Active"],
        ["NMB-004", "Nimbus", "Nimbus Cost Optimizer", "Aditi Verma", "Rakesh Pillai", "Aishwarya Nair", "FinOps", "Production", "Python / FastAPI / ClickHouse", "Active"],
        ["NMB-005", "Nimbus", "Nimbus Terraform Portal", "Saurabh Mishra", "Anjali Bose", "Vivek Sharma", "Cloud Infrastructure", "UAT", "Terraform / React / FastAPI", "In Migration"],
        ["NMB-006", "Nimbus", "Nimbus Disaster Recovery", "Saurabh Mishra", "Anjali Bose", "Kunal Joshi", "Site Reliability", "Production", "Ansible / Python / Bash", "Active"],
    ],
}


def create_sample_excel(output_path: Path = Path("enterprise_applications.xlsx")) -> Path:
    wb = Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    for sheet_name, rows in SHEETS_DATA.items():
        ws = wb.create_sheet(title=sheet_name)
        ws.append(HEADERS)

        for col_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left", vertical="center")

        for row in rows:
            ws.append(row)

        for col_idx, header in enumerate(HEADERS, start=1):
            width = max(len(header), *(len(str(r[col_idx - 1])) for r in rows)) + 4
            ws.column_dimensions[get_column_letter(col_idx)].width = min(width, 34)

        ws.freeze_panes = "A2"

    wb.save(output_path)
    return output_path


if __name__ == "__main__":
    path = create_sample_excel(Path(__file__).resolve().parent / "enterprise_applications.xlsx")
    print(f"Created 5-sheet, 10-column Excel file: {path}")
