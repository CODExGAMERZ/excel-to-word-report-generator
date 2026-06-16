import pandas as pd
import numpy as np

def generate_data():
    np.random.seed(42)
    n_rows = 100

    sales_data = pd.DataFrame({
        'Product': np.random.choice(['Laptop', 'Smartphone', 'Tablet', 'Monitor', 'Keyboard'], n_rows),
        'Region': np.random.choice(['North', 'East', 'South', 'West'], n_rows),
        'Units Sold': np.random.randint(10, 100, n_rows),
        'Revenue': np.random.uniform(100.0, 2000.0, n_rows),
        'Profit Margin': np.random.uniform(0.05, 0.40, n_rows),
        'Customer Rating': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.1, 0.2, 0.45, 0.2])
    })

    employee_data = pd.DataFrame({
        'Department': np.random.choice(['HR', 'Engineering', 'Marketing', 'Sales', 'Finance'], 50),
        'Years of Experience': np.random.randint(1, 15, 50),
        'Monthly Salary': np.random.uniform(3000.0, 12000.0, 50),
        'Performance Score': np.random.choice(['Low', 'Medium', 'High', 'Excellent'], 50, p=[0.1, 0.4, 0.3, 0.2])
    })

    output_path = 'sample_data.xlsx'
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        sales_data.to_excel(writer, sheet_name='Sales Performance', index=False)
        employee_data.to_excel(writer, sheet_name='Employee Directory', index=False)

    print(f"Sample Excel file generated successfully: {output_path}")

if __name__ == '__main__':
    generate_data()
