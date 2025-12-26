import pandas as pd

def create_sample_data(filename="partners_data.xlsx"):
    data = [
        # Partner 1
        {"Partner": "Partner A", "Item Description": "Consulting Services", "Item Value": 5000},
        {"Partner": "Partner A", "Item Description": "Software License", "Item Value": 1200},
        {"Partner": "Partner A", "Item Description": "Travel Expenses", "Item Value": 800},
        
        # Partner 2
        {"Partner": "Partner B", "Item Description": "Marketing Campaign", "Item Value": 15000},
        {"Partner": "Partner B", "Item Description": "Ad Spend", "Item Value": 5000},
        
        # Partner 3
        {"Partner": "Partner C", "Item Description": "Audit Services", "Item Value": 8500},
    ]

    df = pd.DataFrame(data)
    
    # Save to Excel
    df.to_excel(filename, index=False)
    print(f"Sample data created: {filename}")

if __name__ == "__main__":
    create_sample_data()
