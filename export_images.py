import psycopg2

# Connect to PostgreSQL
conn = psycopg2.connect(
    dbname="myprojectdb",
    user="postgres",
    password="Ayush",
    host="localhost",
    port="5432"
)

cursor = conn.cursor()

# Fetch the binary data (change 'id' to the row you want to export)
record_id = 1  # <-- Change this to your target row ID

cursor.execute("""
    SELECT image1, image2, image3, image4 FROM my_app_testreport WHERE id = %s
""", (record_id,))

row = cursor.fetchone()

image_fields = ['image1', 'image2', 'image3', 'image4']

# Save each image
for idx, image_data in enumerate(row):
    if image_data:
        filename = f"output_image_{idx+1}.jpg"
        with open(filename, 'wb') as f:
            f.write(image_data)
        print(f"Saved {filename}")
    else:
        print(f"{image_fields[idx]} is empty.")

# Close connection
cursor.close()
conn.close()
