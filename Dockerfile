# 1. Base Image: Use an official Python image
# Using slim-bookworm for a good balance of size and compatibility
FROM python:3.11-slim-bookworm

# 2. Install System Dependencies
# We need LibreOffice for 'docx2pdf' to work on Linux
RUN apt-get update && apt-get install -y \
    libreoffice \
 && rm -rf /var/lib/apt/lists/*

# 3. Set up the working directory
WORKDIR /app

# 4. Copy and install Python packages
# This copies your requirements.txt file and installs all libraries from it
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# 5. Copy the rest of your app's code
# This copies your .py files, your 'formatronai_system' folder, etc.
COPY . .

# 6. Expose the port
# The $PORT environment variable will be set by the deployment server (like Render)
EXPOSE $PORT

# 7. Run the application
# Use gunicorn (from your requirements) as the production server
# We use the "shell" form (no brackets) so $PORT is correctly read
# --timeout 120: Increase timeout to 120s for your long-running ML/PDF tasks
CMD gunicorn --bind 0.0.0.0:$PORT --timeout 120 formatronai_flask_app:app

