FROM python:3.12-slim
WORKDIR /srv/acqua
COPY integrations/acqua_mcp/requirements.txt /tmp/requirements.txt
RUN pip install --no-cache-dir -r /tmp/requirements.txt
COPY integrations ./integrations
COPY utils ./utils
ENV PORT=8000
EXPOSE 8000
CMD ["python", "-m", "integrations.acqua_mcp.server"]
