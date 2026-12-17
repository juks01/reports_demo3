# Use an official Python runtime as a parent image
FROM python:3.12-slim

# Set the working directory in the container
WORKDIR /app

RUN python -m venv /app/.venv
ENV PATH="/app/.venv/bin:$PATH"
RUN . /app/.venv/bin/activate

# Install any needed dependencies specified in requirements.txt
RUN pip install --upgrade pip
COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt

RUN echo 'if [ -f /app/.venv/bin/activate ]; then . /app/.venv/bin/activate; fi' >> /root/.bashrc
