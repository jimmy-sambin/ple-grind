#!/bin/bash
# usage: mcp.sh <method> <params-json>
SESS_FILE=/filesystem/work/sess.txt
if [ ! -s "$SESS_FILE" ]; then
  curl -s -X POST http://127.0.0.1:8000/mcp/ -H "Content-Type: application/json" -H "Accept: application/json, text/event-stream" \
   -d '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"agent","version":"1"}}}' \
   -D /filesystem/work/hdr.txt > /dev/null
  grep -i '^mcp-session-id' /filesystem/work/hdr.txt | tr -d '\r' | awk '{print $2}' > $SESS_FILE
  SID=$(cat $SESS_FILE)
  curl -s -X POST http://127.0.0.1:8000/mcp/ -H "Content-Type: application/json" -H "Accept: application/json, text/event-stream" -H "mcp-session-id: $SID" \
   -d '{"jsonrpc":"2.0","method":"notifications/initialized"}' > /dev/null
fi
SID=$(cat $SESS_FILE)
curl -s -X POST http://127.0.0.1:8000/mcp/ -H "Content-Type: application/json" -H "Accept: application/json, text/event-stream" -H "mcp-session-id: $SID" \
  -d "{\"jsonrpc\":\"2.0\",\"id\":2,\"method\":\"$1\",\"params\":$2}" | sed 's/^data: //' | grep -v '^$' | grep -v '^event:'
