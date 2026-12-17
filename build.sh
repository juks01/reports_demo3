#!/bin/bash

podman build -t reps3 .
podman run -dit -v ./files/:/app/files/:z --name reps3 reps3:latest
