# -*- coding: utf-8 -*-
"""
Scan-to-BIM WebGL 3D Studio & Embedded HTTP Micro-Server.
Cross-runtime module (CPython 3.x & IronPython 2.7) providing interactive 3D WebGL visualization,
spatial region inspection, point cloud clipping, and bidirectional Revit synchronization.
"""

import sys
import os
import json
import threading
import socket
import subprocess

# Cross-runtime HTTP server & socket server imports
try:
    from http.server import BaseHTTPRequestHandler, HTTPServer
except ImportError:
    from BaseHTTPServer import BaseHTTPRequestHandler, HTTPServer

try:
    from socketserver import ThreadingMixIn
except ImportError:
    from SocketServer import ThreadingMixIn

# Quiet socket errors across Python 2.7 and Python 3.x
try:
    _SOCKET_ERRORS = (socket.error, IOError, ConnectionAbortedError, BrokenPipeError)
except NameError:
    _SOCKET_ERRORS = (socket.error, IOError)

# Python 2 / 3 unicode & bytes compatibility
try:
    _UNICODE_TYPE = unicode
except NameError:
    _UNICODE_TYPE = str


def _to_bytes(text_or_bytes):
    """Encodes string/unicode to UTF-8 bytes cleanly across Python 2.7 and 3.x."""
    if isinstance(text_or_bytes, _UNICODE_TYPE):
        return text_or_bytes.encode("utf-8")
    return text_or_bytes


def _to_str(text_or_bytes):
    """Decodes bytes to string/unicode cleanly across Python 2.7 and 3.x."""
    if hasattr(text_or_bytes, "decode"):
        try:
            return text_or_bytes.decode("utf-8")
        except Exception:
            return text_or_bytes.decode("utf-8", "ignore")
    return str(text_or_bytes)


# -----------------------------------------------------------------------------
# HTML5 / WebGL Studio Template Generator
# -----------------------------------------------------------------------------

STUDIO_HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Scan-to-BIM 3D WebGL Studio</title>
  <!-- Three.js r128 CDN for high-performance WebGL rendering -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/three.js/r128/three.min.js"></script>
  <style>
    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      user-select: none;
      -webkit-user-select: none;
    }
    html, body {
      width: 100%;
      height: 100%;
      overflow: hidden;
      background: #111827;
      color: #F9FAFB;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      font-size: 13px;
      color-scheme: dark;
    }
    #app {
      display: flex;
      flex-direction: column;
      width: 100vw;
      height: 100vh;
    }

    /* Top Action Bar */
    #topBar {
      height: 48px;
      min-height: 48px;
      background: #1F2937;
      border-bottom: 1px solid #374151;
      display: flex;
      align-items: center;
      padding: 0 16px;
      gap: 12px;
      z-index: 100;
    }
    .brand-group {
      display: flex;
      align-items: center;
      gap: 8px;
      font-weight: 700;
      font-size: 14px;
      letter-spacing: 0.5px;
      color: #F9FAFB;
      margin-right: 6px;
    }
    .brand-icon {
      width: 20px;
      height: 20px;
      fill: #3B82F6;
    }
    .badge-v5 {
      background: #3B82F6;
      color: #FFFFFF;
      font-size: 10px;
      font-weight: 700;
      padding: 2px 6px;
      border-radius: 4px;
      letter-spacing: 0.5px;
    }
    .conn-pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 3px 10px;
      border-radius: 9999px;
      font-size: 11px;
      font-weight: 600;
      background: #111827;
      border: 1px solid #374151;
      color: #9CA3AF;
      transition: all 0.2s ease;
    }
    .conn-pill.live {
      border-color: #10B981;
      color: #34D399;
      background: rgba(16, 185, 129, 0.15);
    }
    .conn-pill.offline {
      border-color: #EF4444;
      color: #F87171;
      background: rgba(239, 68, 68, 0.15);
    }
    .conn-dot {
      width: 7px;
      height: 7px;
      border-radius: 50%;
      background: currentColor;
    }
    .v-divider {
      width: 1px;
      height: 24px;
      background: #374151;
      margin: 0 4px;
    }

    /* Mode & Tool Buttons */
    .btn-group {
      display: inline-flex;
      background: #111827;
      border: 1px solid #374151;
      border-radius: 6px;
      overflow: hidden;
    }
    .btn-tool {
      background: transparent;
      border: none;
      color: #9CA3AF;
      padding: 6px 12px;
      font-size: 12px;
      font-weight: 500;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.15s ease;
    }
    .btn-tool:hover {
      background: #374151;
      color: #F9FAFB;
    }
    .btn-tool.active {
      background: #3B82F6;
      color: #FFFFFF;
      font-weight: 600;
    }

    .tool-label {
      color: #9CA3AF;
      font-size: 11px;
      font-weight: 600;
      text-transform: uppercase;
      letter-spacing: 0.5px;
    }
    .studio-select {
      background: #111827;
      color: #F9FAFB;
      border: 1px solid #374151;
      border-radius: 6px;
      padding: 5px 8px;
      font-size: 12px;
      outline: none;
      cursor: pointer;
    }
    .studio-select:focus {
      border-color: #3B82F6;
    }
    .studio-select option, .region-action-select option {
      background-color: #111827;
      color: #F9FAFB;
    }

    .slider-ctrl {
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .slider-ctrl input[type="range"] {
      width: 75px;
      height: 4px;
      background: #374151;
      border-radius: 2px;
      outline: none;
      accent-color: #3B82F6;
      cursor: pointer;
    }
    .slider-val {
      font-size: 11px;
      color: #D1D5DB;
      min-width: 24px;
      font-family: monospace;
    }

    .z-clip-group {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: #111827;
      border: 1px solid #374151;
      border-radius: 6px;
      padding: 3px 8px;
    }
    .z-clip-group input[type="range"] {
      width: 65px;
      height: 4px;
      background: #374151;
      border-radius: 2px;
      outline: none;
      accent-color: #06B6D4;
      cursor: pointer;
    }

    .btn-preset {
      background: #111827;
      border: 1px solid #374151;
      border-radius: 5px;
      color: #D1D5DB;
      padding: 5px 9px;
      font-size: 11px;
      font-weight: 500;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .btn-preset:hover {
      background: #374151;
      color: #FFFFFF;
      border-color: #4B5563;
    }

    /* Main Workspace Layout */
    #mainLayout {
      flex: 1;
      display: flex;
      overflow: hidden;
      position: relative;
    }

    /* 3D Viewport */
    #viewportContainer {
      flex: 1;
      position: relative;
      background: #0B0F19;
      overflow: hidden;
    }
    #studioCanvas {
      width: 100%;
      height: 100%;
      display: block;
      cursor: grab;
    }
    #studioCanvas:active {
      cursor: grabbing;
    }

    /* Marquee Selection Overlay Box */
    #marqueeBox {
      position: absolute;
      border: 2px dashed #06B6D4;
      background: rgba(6, 182, 212, 0.18);
      pointer-events: none;
      display: none;
      z-index: 40;
    }

    /* 3D Tooltip */
    #hoverTooltip {
      position: absolute;
      display: none;
      pointer-events: none;
      background: rgba(17, 24, 39, 0.94);
      backdrop-filter: blur(8px);
      border: 1px solid #4B5563;
      border-radius: 6px;
      padding: 8px 12px;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.6);
      font-size: 12px;
      z-index: 50;
      max-width: 260px;
    }
    #hoverTooltip .tip-title {
      font-weight: 700;
      color: #F9FAFB;
      margin-bottom: 4px;
      display: flex;
      align-items: center;
      gap: 6px;
    }
    #hoverTooltip .tip-pill {
      font-size: 10px;
      padding: 1px 6px;
      border-radius: 4px;
      font-weight: 600;
    }
    #hoverTooltip .tip-detail {
      color: #9CA3AF;
      font-size: 11px;
      margin-top: 2px;
      line-height: 1.4;
    }
    #hoverTooltip .tip-hint {
      margin-top: 6px;
      font-size: 10px;
      color: #60A5FA;
      font-style: italic;
    }

    /* Floating Marquee Bulk Action HUD */
    #marqueeHud {
      position: absolute;
      top: 16px;
      left: 50%;
      transform: translateX(-50%);
      background: rgba(31, 41, 55, 0.95);
      border: 1px solid #3B82F6;
      border-radius: 8px;
      box-shadow: 0 12px 30px rgba(0, 0, 0, 0.7);
      padding: 8px 16px;
      display: none;
      align-items: center;
      gap: 10px;
      z-index: 60;
    }
    .hud-title {
      font-weight: 600;
      color: #F9FAFB;
      font-size: 12px;
      margin-right: 6px;
    }
    .hud-btn {
      border: none;
      border-radius: 5px;
      padding: 5px 12px;
      font-size: 11px;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .hud-btn.btn-inc {
      background: #10B981;
      color: #FFFFFF;
    }
    .hud-btn.btn-inc:hover { background: #059669; }
    .hud-btn.btn-exc {
      background: #EF4444;
      color: #FFFFFF;
    }
    .hud-btn.btn-exc:hover { background: #DC2626; }
    .hud-btn.btn-eqp {
      background: #A855F7;
      color: #FFFFFF;
    }
    .hud-btn.btn-eqp:hover { background: #9333EA; }
    .hud-btn.btn-clr {
      background: #4B5563;
      color: #F9FAFB;
    }
    .hud-btn.btn-clr:hover { background: #6B7280; }

    /* Quick Stats Overlay */
    .quick-stats {
      position: absolute;
      bottom: 12px;
      left: 14px;
      background: rgba(17, 24, 39, 0.85);
      border: 1px solid #374151;
      border-radius: 6px;
      padding: 5px 10px;
      font-size: 11px;
      color: #9CA3AF;
      pointer-events: none;
      z-index: 20;
    }
    .quick-stats span {
      color: #F9FAFB;
      font-weight: 600;
    }

    /* Engine Renderer Badge */
    .renderer-badge {
      position: absolute;
      bottom: 12px;
      right: 14px;
      background: rgba(17, 24, 39, 0.85);
      border: 1px solid #374151;
      border-radius: 6px;
      padding: 4px 8px;
      font-size: 10px;
      color: #60A5FA;
      font-weight: 600;
      pointer-events: none;
      z-index: 20;
    }

    /* Toast Notification */
    #studioToast {
      position: absolute;
      top: 16px;
      right: 16px;
      background: #1F2937;
      border: 1px solid #3B82F6;
      border-radius: 6px;
      padding: 8px 14px;
      color: #F9FAFB;
      font-size: 12px;
      font-weight: 500;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.5);
      display: none;
      z-index: 70;
      transition: opacity 0.3s ease;
    }

    /* Right Inspector & Revit Sync Panel */
    #inspectorPanel {
      width: 320px;
      min-width: 280px;
      max-width: 400px;
      background: #1F2937;
      border-left: 1px solid #374151;
      display: flex;
      flex-direction: column;
      overflow: hidden;
      z-index: 80;
    }
    .panel-header {
      padding: 12px 14px;
      border-bottom: 1px solid #374151;
      display: flex;
      align-items: center;
      justify-content: space-between;
      background: #111827;
    }
    .panel-header h3 {
      font-size: 13px;
      font-weight: 700;
      color: #F9FAFB;
    }
    .panel-badge {
      background: #374151;
      color: #D1D5DB;
      font-size: 11px;
      padding: 2px 7px;
      border-radius: 9999px;
      font-weight: 600;
    }

    /* Region Bulk Action Strip */
    .region-bulk-strip {
      display: flex;
      gap: 6px;
      padding: 8px 14px;
      background: #1F2937;
      border-bottom: 1px solid #374151;
    }
    .btn-mini {
      flex: 1;
      background: #111827;
      border: 1px solid #374151;
      border-radius: 4px;
      color: #D1D5DB;
      padding: 4px 6px;
      font-size: 10px;
      font-weight: 600;
      cursor: pointer;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      transition: all 0.15s ease;
    }
    .btn-mini:hover {
      background: #374151;
      color: #FFFFFF;
      border-color: #4B5563;
    }

    /* Region List */
    #regionList {
      flex: 1;
      overflow-y: auto;
      padding: 10px 14px;
      display: flex;
      flex-direction: column;
      gap: 8px;
    }
    #regionList::-webkit-scrollbar {
      width: 6px;
    }
    #regionList::-webkit-scrollbar-thumb {
      background: #374151;
      border-radius: 3px;
    }

    .region-card {
      background: #111827;
      border: 1px solid #374151;
      border-radius: 6px;
      padding: 8px 10px;
      transition: all 0.15s ease;
      cursor: pointer;
    }
    .region-card:hover {
      border-color: #4B5563;
      background: #162032;
    }
    .region-card.selected {
      border-color: #3B82F6;
      box-shadow: 0 0 0 1px #3B82F6;
    }
    .region-card-top {
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .region-card-top input[type="checkbox"] {
      cursor: pointer;
      accent-color: #10B981;
    }
    .region-dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      flex-shrink: 0;
    }
    .region-name {
      font-weight: 600;
      color: #F9FAFB;
      font-size: 12px;
      flex: 1;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .region-card-body {
      margin-top: 6px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
    }
    .region-dims {
      color: #9CA3AF;
      font-size: 11px;
      font-family: monospace;
    }
    .region-pts {
      font-size: 10px;
      color: #60A5FA;
      background: rgba(59, 130, 246, 0.15);
      padding: 1px 5px;
      border-radius: 4px;
    }
    .region-action-select {
      background: #1F2937;
      border: 1px solid #374151;
      border-radius: 4px;
      color: #F9FAFB;
      font-size: 11px;
      padding: 3px 6px;
      outline: none;
      cursor: pointer;
    }
    .region-action-select:focus {
      border-color: #3B82F6;
    }

    /* Candidate Elements Summary */
    .summary-box {
      border-top: 1px solid #374151;
      padding: 10px 14px;
      background: #162032;
    }
    .summary-box h4 {
      font-size: 11px;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      color: #9CA3AF;
      margin-bottom: 6px;
    }
    .summary-pills {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }
    .sum-pill {
      background: #1F2937;
      border: 1px solid #374151;
      border-radius: 4px;
      padding: 2px 7px;
      font-size: 11px;
      color: #D1D5DB;
    }
    .sum-pill span {
      font-weight: 700;
      color: #F9FAFB;
    }

    /* Revit Sync Actions Panel (Pinned to Bottom) */
    #revitSyncPanel {
      border-top: 1px solid #374151;
      padding: 12px 14px;
      background: #111827;
      display: flex;
      flex-direction: column;
      gap: 8px;
    }
    .sync-btn {
      width: 100%;
      border: none;
      border-radius: 6px;
      padding: 8px 12px;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      transition: all 0.15s ease;
    }
    .btn-refit {
      background: #3B82F6;
      color: #FFFFFF;
    }
    .btn-refit:hover { background: #2563EB; }
    .btn-preview {
      background: #0D9488;
      color: #FFFFFF;
    }
    .btn-preview:hover { background: #0F766E; }
    .btn-bake {
      background: #10B981;
      color: #FFFFFF;
    }
    .btn-bake:hover { background: #059669; }
    .sync-status {
      font-size: 10px;
      color: #9CA3AF;
      text-align: center;
      margin-top: 2px;
    }
  </style>
</head>
<body>
  <div id="app">
    <!-- Top Action Bar -->
    <header id="topBar">
      <div class="brand-group">
        <svg class="brand-icon" viewBox="0 0 24 24">
          <path d="M12 2L2 7l10 5 10-5-10-5zM2 17l10 5 10-5M2 12l10 5 10-5" stroke="#3B82F6" stroke-width="2" fill="none" stroke-linecap="round" stroke-linejoin="round"/>
        </svg>
        <span>Scan-to-BIM 3D Studio</span>
        <span class="badge-v5">v5</span>
      </div>

      <div id="connPill" class="conn-pill live">
        <span class="conn-dot"></span>
        <span id="connText">Live</span>
      </div>

      <div class="v-divider"></div>

      <!-- Interaction Mode Group -->
      <div class="btn-group">
        <button id="modeOrbit" class="btn-tool active" onclick="setInteractionMode('orbit')">
          Orbit / Click
        </button>
        <button id="modeMarquee" class="btn-tool" onclick="setInteractionMode('marquee')">
          Marquee (Shift+Drag)
        </button>
        <button id="modeDrawBox" class="btn-tool" onclick="setInteractionMode('draw_box')">
          Draw Exclude Box (Alt+Drag)
        </button>
      </div>

      <div class="v-divider"></div>

      <!-- Color Mode -->
      <label class="tool-label">Color:</label>
      <select id="colorModeSelect" class="studio-select" onchange="onColorModeChanged(this.value)">
        <option value="category">By Category / Inlier</option>
        <option value="elevation">By Elevation (Z-Ramp)</option>
        <option value="action">By Region Action</option>
      </select>

      <!-- Point Size -->
      <div class="slider-ctrl">
        <label class="tool-label">Size:</label>
        <input type="range" id="pointSizeSlider" min="1.5" max="6.0" step="0.5" value="2.5" oninput="onPointSizeChanged(this.value)">
        <span id="pointSizeVal" class="slider-val">2.5</span>
      </div>

      <div class="v-divider"></div>

      <!-- Z-Min / Z-Max Live Sliders -->
      <div class="z-clip-group">
        <label class="tool-label">Z-Clip:</label>
        <span style="color:#9CA3AF; font-size:10px;">Min:</span>
        <input type="range" id="zMinSlider" oninput="onZClipChanged()">
        <span id="zMinVal" class="slider-val">0.0'</span>
        <span style="color:#9CA3AF; font-size:10px;">Max:</span>
        <input type="range" id="zMaxSlider" oninput="onZClipChanged()">
        <span id="zMaxVal">10.0'</span>
      </div>

      <div class="v-divider"></div>

      <!-- Camera Presets -->
      <div class="btn-group">
        <button class="btn-preset" onclick="setCameraPreset('iso')">Iso</button>
        <button class="btn-preset" onclick="setCameraPreset('top')">Top</button>
        <button class="btn-preset" onclick="setCameraPreset('front')">Front</button>
        <button class="btn-preset" onclick="setCameraPreset('reset')">Reset</button>
      </div>
    </header>

    <!-- Main Workspace -->
    <div id="mainLayout">
      <!-- 3D Canvas Viewport -->
      <div id="viewportContainer">
        <canvas id="studioCanvas"></canvas>
        <div id="marqueeBox"></div>
        <div id="hoverTooltip"></div>

        <!-- Floating Bulk Action HUD -->
        <div id="marqueeHud">
          <span id="marqueeHudText" class="hud-title">0 regions selected</span>
          <button class="hud-btn btn-inc" onclick="applyBulkAction('Include')">Include</button>
          <button class="hud-btn btn-exc" onclick="applyBulkAction('Exclude')">Exclude</button>
          <button class="hud-btn btn-eqp" onclick="applyBulkAction('EquipmentBox')">Equipment Box</button>
          <button class="hud-btn btn-clr" onclick="clearMarqueeSelection()">Cancel</button>
        </div>

        <!-- Quick Stats -->
        <div class="quick-stats">
          Points: <span id="statPoints">0</span> |
          Regions: <span id="statRegions">0</span> |
          Walls: <span id="statWalls">0</span> |
          Slabs: <span id="statSlabs">0</span>
        </div>

        <!-- Engine Badge -->
        <div id="engineBadge" class="renderer-badge">WebGL (Three.js)</div>

        <!-- Toast -->
        <div id="studioToast"></div>
      </div>

      <!-- Right Side Inspector & Revit Sync Panel -->
      <div id="inspectorPanel">
        <div class="panel-header">
          <h3>Region Inspector</h3>
          <span id="regionCountBadge" class="panel-badge">0 Regions</span>
        </div>

        <div class="region-bulk-strip">
          <button class="btn-mini" onclick="setAllRegionsAction('Include')">All Include</button>
          <button class="btn-mini" onclick="setAllRegionsAction('Exclude')">All Exclude</button>
          <button class="btn-mini" onclick="setAllRegionsAction('EquipmentBox')">All Equipment</button>
        </div>

        <!-- Scrollable Region List -->
        <div id="regionList"></div>

        <!-- Detected Elements Summary -->
        <div class="summary-box">
          <h4>Detected BIM Elements</h4>
          <div class="summary-pills">
            <div class="sum-pill">Walls: <span id="sumWalls">0</span></div>
            <div class="sum-pill">Floors: <span id="sumFloors">0</span></div>
            <div class="sum-pill">Ceilings: <span id="sumCeilings">0</span></div>
          </div>
        </div>

        <!-- Revit Sync Actions Panel -->
        <div id="revitSyncPanel">
          <button class="sync-btn btn-refit" onclick="sendRevitAction('refit_regions')">
            Re-Fit Included Regions
          </button>
          <button class="sync-btn btn-preview" onclick="sendRevitAction('toggle_preview')">
            Preview & Isolate in Revit
          </button>
          <button class="sync-btn btn-bake" onclick="sendRevitAction('bake')">
            Bake Checked Elements
          </button>
          <div id="revitSyncStatus" class="sync-status">Ready for Revit Sync</div>
        </div>
      </div>
    </div>
  </div>

  <!-- Embedded Initial State JSON -->
  <script id="embeddedState" type="application/json">__INITIAL_STATE_JSON__</script>

  <!-- Studio Client-Side Application Logic -->
  <script>
    (function() {
      // Configuration & Globals
      var API_BASE_URL = "__API_BASE_URL__";
      var rawScript = document.getElementById("embeddedState");
      var state = {};
      try {
        state = JSON.parse(rawScript.textContent || "{}");
      } catch (e) {
        state = {};
      }

      var currentInteractionMode = "orbit"; // "orbit", "marquee", "draw_box"
      var currentColorMode = "category"; // "category", "elevation", "action"
      var currentPointSize = 2.5;
      var zMinClip = -999.0;
      var zMaxClip = 999.0;
      var zDataMin = -10.0;
      var zDataMax = 20.0;
      var selectedRegionIds = [];
      var activeRenderer = null;
      var isInteracting = false;

      // Color Constants
      var ACTION_COLORS = {
        "Include": "#10B981",
        "Exclude": "#EF4444",
        "EquipmentBox": "#A855F7"
      };

      var CATEGORY_COLORS = {
        "Walls": "#F97316",
        "Floors": "#0D9488",
        "Ceilings": "#8B5CF6",
        "Inlier": "#10B981",
        "Noise": "#EF4444",
        "Neutral": "#3B82F6"
      };

      // Toast feedback helper
      function showToast(msg) {
        var t = document.getElementById("studioToast");
        if (!t) return;
        t.textContent = msg;
        t.style.display = "block";
        t.style.opacity = "1";
        setTimeout(function() {
          t.style.opacity = "0";
          setTimeout(function() { t.style.display = "none"; }, 300);
        }, 2200);
      }

      // Normalization of state data
      function normalizeState(s) {
        s = s || {};
        s.points = s.points || [];
        s.cluster_regions = s.cluster_regions || s.regions || [];

        // Support candidates nested under s.candidates as well as top-level
        var cands = s.candidates || {};
        s.walls = s.walls || cands.walls || [];
        s.floors = s.floors || cands.floors || [];
        s.ceilings = s.ceilings || cands.ceilings || [];
        s.levels = s.levels || cands.levels || [];

        // Support s.audit as well as s.point_cloud_audit
        s.audit = s.audit || s.point_cloud_audit || {};
        s.point_cloud_audit = s.audit;

        // If points is empty, automatically synthesize from inlier_sample + noise_sample
        if ((!s.points || s.points.length === 0) && (s.audit.inlier_sample || s.audit.noise_sample)) {
          var inliers = s.audit.inlier_sample || [];
          var noise = s.audit.noise_sample || [];
          s.noiseStartIdx = inliers.length;
          s.points = inliers.concat(noise);
        }

        // Compute overall bounds if not provided
        var minX = Infinity, maxX = -Infinity;
        var minY = Infinity, maxY = -Infinity;
        var minZ = Infinity, maxZ = -Infinity;

        if (s.points && s.points.length > 0) {
          for (var i = 0; i < s.points.length; i++) {
            var pt = s.points[i];
            if (pt[0] < minX) minX = pt[0];
            if (pt[0] > maxX) maxX = pt[0];
            if (pt[1] < minY) minY = pt[1];
            if (pt[1] > maxY) maxY = pt[1];
            if (pt[2] < minZ) minZ = pt[2];
            if (pt[2] > maxZ) maxZ = pt[2];
          }
        }
        if (s.cluster_regions && s.cluster_regions.length > 0) {
          for (var j = 0; j < s.cluster_regions.length; j++) {
            var b = s.cluster_regions[j].bounds || s.cluster_regions[j].Bounds || [0,0,0,0,0,0];
            if (b[0] < minX) minX = b[0];
            if (b[1] > maxX) maxX = b[1];
            if (b[2] < minY) minY = b[2];
            if (b[3] > maxY) maxY = b[3];
            if (b[4] < minZ) minZ = b[4];
            if (b[5] > maxZ) maxZ = b[5];
          }
        }

        if (minX === Infinity) {
          minX = -15; maxX = 15; minY = -15; maxY = 15; minZ = 0; maxZ = 12;
        }

        s.bounds = [minX, maxX, minY, maxY, minZ, maxZ];
        zDataMin = minZ;
        zDataMax = maxZ;

        // Ensure regions have uniform fields
        for (var k = 0; k < s.cluster_regions.length; k++) {
          var r = s.cluster_regions[k];
          r.region_id = r.region_id || r.RegionId || ("REG_" + (k + 1));
          r.name = r.name || r.Name || ("Region " + (k + 1));
          r.action = r.action || r.action_mode || r.ActionMode || "Include";
          r.classification = r.classification || r.Classification || "Cluster";
          r.bounds = r.bounds || r.Bounds || [0, 0, 0, 0, 0, 0];
          r.point_count = r.point_count || r.PointCount || 0;
        }

        return s;
      }

      state = normalizeState(state);

      // Initialize UI controls
      function initControls() {
        var zMinSlider = document.getElementById("zMinSlider");
        var zMaxSlider = document.getElementById("zMaxSlider");
        var zMinVal = document.getElementById("zMinVal");
        var zMaxVal = document.getElementById("zMaxVal");

        var zc = state.z_clip;
        var minBound = (zc && typeof zc.scan_z_min === "number") ? zc.scan_z_min : (zDataMin - 2);
        var maxBound = (zc && typeof zc.scan_z_max === "number") ? zc.scan_z_max : (zDataMax + 2);
        var initMin = (zc && typeof zc.z_min_clip === "number") ? zc.z_min_clip : Math.floor(zDataMin - 1);
        var initMax = (zc && typeof zc.z_max_clip === "number") ? zc.z_max_clip : Math.ceil(zDataMax + 1);

        zMinSlider.min = Math.floor(minBound);
        zMinSlider.max = Math.ceil(maxBound);
        zMinSlider.step = 0.5;
        zMinSlider.value = initMin;
        zMinVal.textContent = parseFloat(initMin).toFixed(1) + "'";

        zMaxSlider.min = Math.floor(minBound);
        zMaxSlider.max = Math.ceil(maxBound);
        zMaxSlider.step = 0.5;
        zMaxSlider.value = initMax;
        zMaxVal.textContent = parseFloat(initMax).toFixed(1) + "'";

        zMinClip = initMin;
        zMaxClip = initMax;

        updateStats();
        renderRegionList();
      }

      function updateStats() {
        document.getElementById("statPoints").textContent = (state.points ? state.points.length : 0).toLocaleString();
        document.getElementById("statRegions").textContent = state.cluster_regions.length;
        document.getElementById("statWalls").textContent = state.walls.length;
        document.getElementById("statSlabs").textContent = (state.floors.length + state.ceilings.length);

        document.getElementById("sumWalls").textContent = state.walls.length;
        document.getElementById("sumFloors").textContent = state.floors.length;
        document.getElementById("sumCeilings").textContent = state.ceilings.length;
        document.getElementById("regionCountBadge").textContent = state.cluster_regions.length + " Regions";
      }

      // Inspector Region List Rendering
      function renderRegionList() {
        var list = document.getElementById("regionList");
        if (!list) return;
        list.innerHTML = "";

        for (var i = 0; i < state.cluster_regions.length; i++) {
          (function(r) {
            var card = document.createElement("div");
            card.className = "region-card" + (selectedRegionIds.indexOf(r.region_id) !== -1 ? " selected" : "");
            card.dataset.regionId = r.region_id;

            var topRow = document.createElement("div");
            topRow.className = "region-card-top";

            var chk = document.createElement("input");
            chk.type = "checkbox";
            chk.checked = (r.action === "Include");
            chk.onclick = function(ev) {
              ev.stopPropagation();
              var newAction = chk.checked ? "Include" : "Exclude";
              setRegionAction(r.region_id, newAction);
            };

            var dot = document.createElement("div");
            dot.className = "region-dot";
            dot.style.background = ACTION_COLORS[r.action] || "#10B981";

            var nameSpan = document.createElement("span");
            nameSpan.className = "region-name";
            nameSpan.textContent = r.name;
            nameSpan.title = r.name + " (" + r.classification + ")";

            topRow.appendChild(chk);
            topRow.appendChild(dot);
            topRow.appendChild(nameSpan);

            var bodyRow = document.createElement("div");
            bodyRow.className = "region-card-body";

            var b = r.bounds || [0,0,0,0,0,0];
            var dx = Math.abs(b[1] - b[0]).toFixed(1);
            var dy = Math.abs(b[3] - b[2]).toFixed(1);
            var dz = Math.abs(b[5] - b[4]).toFixed(1);

            var dims = document.createElement("span");
            dims.className = "region-dims";
            dims.textContent = dx + "' x " + dy + "' x " + dz + "'";

            var pts = document.createElement("span");
            pts.className = "region-pts";
            pts.textContent = (r.point_count || 0).toLocaleString() + " pts";

            var sel = document.createElement("select");
            sel.className = "region-action-select";
            var optInc = new Option("Include", "Include", false, r.action === "Include");
            var optExc = new Option("Exclude", "Exclude", false, r.action === "Exclude");
            var optEqp = new Option("EquipmentBox", "EquipmentBox", false, r.action === "EquipmentBox");
            sel.add(optInc);
            sel.add(optExc);
            sel.add(optEqp);
            sel.onchange = function(ev) {
              ev.stopPropagation();
              setRegionAction(r.region_id, sel.value);
            };

            bodyRow.appendChild(dims);
            bodyRow.appendChild(pts);
            bodyRow.appendChild(sel);

            card.appendChild(topRow);
            card.appendChild(bodyRow);

            card.onclick = function() {
              cycleRegionAction(r.region_id);
            };

            list.appendChild(card);
          })(state.cluster_regions[i]);
        }
      }

      // Interaction Modes
      window.setInteractionMode = function(mode) {
        currentInteractionMode = mode;
        var btnOrbit = document.getElementById("modeOrbit");
        var btnMarquee = document.getElementById("modeMarquee");
        var btnDrawBox = document.getElementById("modeDrawBox");

        btnOrbit.classList.toggle("active", mode === "orbit");
        btnMarquee.classList.toggle("active", mode === "marquee");
        btnDrawBox.classList.toggle("active", mode === "draw_box");

        showToast("Active Mode: " + (mode === "orbit" ? "Orbit / Click" : (mode === "marquee" ? "Marquee (Shift+Drag)" : "Draw Exclude Box (Alt+Drag)")));
      };

      // Color Mode
      window.onColorModeChanged = function(val) {
        currentColorMode = val;
        if (activeRenderer) activeRenderer.updateColors();
      };

      // Point Size
      window.onPointSizeChanged = function(val) {
        currentPointSize = parseFloat(val);
        document.getElementById("pointSizeVal").textContent = currentPointSize.toFixed(1);
        if (activeRenderer) activeRenderer.updatePointSize(currentPointSize);
      };

      // Z-Clip
      var zClipDebounceTimer = null;
      window.onZClipChanged = function() {
        var minVal = parseFloat(document.getElementById("zMinSlider").value);
        var maxVal = parseFloat(document.getElementById("zMaxSlider").value);
        if (minVal > maxVal) {
          var tmp = minVal; minVal = maxVal; maxVal = tmp;
        }
        zMinClip = minVal;
        zMaxClip = maxVal;
        document.getElementById("zMinVal").textContent = minVal.toFixed(1) + "'";
        document.getElementById("zMaxVal").textContent = maxVal.toFixed(1) + "'";
        if (activeRenderer) activeRenderer.updateZClip();

        if (zClipDebounceTimer) clearTimeout(zClipDebounceTimer);
        zClipDebounceTimer = setTimeout(function() {
          sendCommand({
            cmd: "set_z_clip",
            z_min_clip: zMinClip,
            z_max_clip: zMaxClip
          });
        }, 150);
      };

      // Camera Presets
      window.setCameraPreset = function(preset) {
        if (activeRenderer && activeRenderer.setPreset) {
          activeRenderer.setPreset(preset);
        }
      };

      // Commands: Single Region Action
      window.setRegionAction = function(regionId, newAction) {
        for (var i = 0; i < state.cluster_regions.length; i++) {
          if (state.cluster_regions[i].region_id === regionId) {
            state.cluster_regions[i].action = newAction;
            break;
          }
        }
        renderRegionList();
        if (activeRenderer) activeRenderer.syncRegions();

        sendCommand({
          cmd: "set_region_action",
          region_id: regionId,
          action_mode: newAction
        });
      };

      window.cycleRegionAction = function(regionId) {
        var cur = "Include";
        for (var i = 0; i < state.cluster_regions.length; i++) {
          if (state.cluster_regions[i].region_id === regionId) {
            cur = state.cluster_regions[i].action;
            break;
          }
        }
        var next = (cur === "Include") ? "Exclude" : ((cur === "Exclude") ? "EquipmentBox" : "Include");
        setRegionAction(regionId, next);
      };

      // Commands: Bulk Region Action
      window.applyBulkAction = function(action) {
        if (selectedRegionIds.length === 0) return;
        for (var i = 0; i < state.cluster_regions.length; i++) {
          if (selectedRegionIds.indexOf(state.cluster_regions[i].region_id) !== -1) {
            state.cluster_regions[i].action = action;
          }
        }
        renderRegionList();
        if (activeRenderer) activeRenderer.syncRegions();

        sendCommand({
          cmd: "bulk_region_action",
          region_ids: selectedRegionIds.slice(),
          action_mode: action
        });
        clearMarqueeSelection();
      };

      window.setAllRegionsAction = function(action) {
        var allIds = [];
        for (var i = 0; i < state.cluster_regions.length; i++) {
          state.cluster_regions[i].action = action;
          allIds.push(state.cluster_regions[i].region_id);
        }
        renderRegionList();
        if (activeRenderer) activeRenderer.syncRegions();

        sendCommand({
          cmd: "bulk_region_action",
          region_ids: allIds,
          action_mode: action
        });
      };

      window.clearMarqueeSelection = function() {
        selectedRegionIds = [];
        document.getElementById("marqueeHud").style.display = "none";
        renderRegionList();
        if (activeRenderer) activeRenderer.syncSelection();
      };

      // Candidate Wall/Slab/Ceiling Click Toggle
      window.toggleCandidateChecked = function(uid, checked) {
        var found = false;
        for (var i = 0; i < state.walls.length; i++) {
          if (state.walls[i].uid === uid) {
            state.walls[i].checked = checked;
            found = true;
            break;
          }
        }
        if (!found) {
          for (var j = 0; j < state.floors.length; j++) {
            if (state.floors[j].uid === uid) {
              state.floors[j].checked = checked;
              found = true;
              break;
            }
          }
        }
        if (!found) {
          for (var k = 0; k < state.ceilings.length; k++) {
            if (state.ceilings[k].uid === uid) {
              state.ceilings[k].checked = checked;
              found = true;
              break;
            }
          }
        }
        if (activeRenderer) activeRenderer.syncCandidates();
        sendCommand({
          cmd: "set_candidate_checked",
          uid: uid,
          checked: checked
        });
      };

      // Revit Sync Actions
      window.sendRevitAction = function(act) {
        var statusEl = document.getElementById("revitSyncStatus");
        statusEl.textContent = "Sending " + act + " to Revit...";
        sendCommand({
          cmd: "revit_action",
          revit_action: act
        }, function(resp) {
          statusEl.textContent = "Revit: " + (resp.message || "Action Completed");
          showToast("Revit: " + (resp.message || act + " triggered"));
        });
      };

      // Dispatch command via HTTP POST
      function sendCommand(payload, cb) {
        var url = (API_BASE_URL || "") + "/api/command";
        fetch(url, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload)
        })
        .then(function(res) { return res.json(); })
        .then(function(data) {
          if (cb) cb(data);
          else showToast("Action synchronized");
        })
        .catch(function(err) {
          console.warn("Command dispatch error:", err);
          if (cb) cb({ status: "error", message: err.toString() });
        });
      }

      // Background Polling GET /api/state
      function pollServerState() {
        if (isInteracting) return;
        var url = (API_BASE_URL || "") + "/api/state";
        fetch(url)
        .then(function(res) { return res.json(); })
        .then(function(data) {
          var connPill = document.getElementById("connPill");
          var connText = document.getElementById("connText");
          if (connPill && connText) {
            connPill.className = "conn-pill live";
            connText.textContent = "Live";
          }
          if (data) {
            // Compare & update regions by lightweight signature
            var incRegions = data.cluster_regions || data.regions || null;
            if (incRegions && Array.isArray(incRegions)) {
              var curRegSig = state.cluster_regions.map(function(r) {
                return (r.region_id || "") + ":" + (r.action || r.action_mode || "");
              }).join("|");
              var incRegSig = incRegions.map(function(r) {
                return (r.region_id || r.RegionId || "") + ":" + (r.action || r.action_mode || r.ActionMode || "Include");
              }).join("|");

              if (curRegSig !== incRegSig) {
                state.cluster_regions = incRegions;
                for (var k = 0; k < state.cluster_regions.length; k++) {
                  var r = state.cluster_regions[k];
                  r.region_id = r.region_id || r.RegionId || ("REG_" + (k + 1));
                  r.name = r.name || r.Name || ("Region " + (k + 1));
                  r.action = r.action || r.action_mode || r.ActionMode || "Include";
                  r.classification = r.classification || r.Classification || "Cluster";
                  r.bounds = r.bounds || r.Bounds || [0, 0, 0, 0, 0, 0];
                  r.point_count = r.point_count || r.PointCount || 0;
                }
                renderRegionList();
                if (activeRenderer && activeRenderer.syncRegions) activeRenderer.syncRegions();
              }
            }

            // Compare & update candidates by signature (len + checked count)
            var cands = data.candidates || {};
            var incWalls = data.walls || cands.walls || null;
            var incFloors = data.floors || cands.floors || null;
            var incCeilings = data.ceilings || cands.ceilings || null;

            if (incWalls || incFloors || incCeilings) {
              var wList = incWalls || state.walls || [];
              var fList = incFloors || state.floors || [];
              var cList = incCeilings || state.ceilings || [];

              function getCheckedCount(arr) {
                var c = 0;
                for (var ci = 0; ci < arr.length; ci++) {
                  if (arr[ci].checked !== false && arr[ci].is_checked !== false) c++;
                }
                return c;
              }

              var curCandSig = state.walls.length + ":" + getCheckedCount(state.walls) + "|" +
                               state.floors.length + ":" + getCheckedCount(state.floors) + "|" +
                               state.ceilings.length + ":" + getCheckedCount(state.ceilings);

              var incCandSig = wList.length + ":" + getCheckedCount(wList) + "|" +
                               fList.length + ":" + getCheckedCount(fList) + "|" +
                               cList.length + ":" + getCheckedCount(cList);

              if (curCandSig !== incCandSig) {
                if (incWalls) state.walls = incWalls;
                if (incFloors) state.floors = incFloors;
                if (incCeilings) state.ceilings = incCeilings;
                if (activeRenderer && activeRenderer.syncCandidates) activeRenderer.syncCandidates();
              }
            }

            // Update Z-Clip if changed externally in WPF
            if (data.z_clip) {
              var zc = data.z_clip;
              if (typeof zc.z_min_clip === "number" && typeof zc.z_max_clip === "number") {
                if (Math.abs(zMinClip - zc.z_min_clip) > 0.05 || Math.abs(zMaxClip - zc.z_max_clip) > 0.05) {
                  zMinClip = zc.z_min_clip;
                  zMaxClip = zc.z_max_clip;
                  var sliderMin = document.getElementById("zMinSlider");
                  var sliderMax = document.getElementById("zMaxSlider");
                  if (sliderMin) sliderMin.value = zMinClip;
                  if (sliderMax) sliderMax.value = zMaxClip;
                  var valMin = document.getElementById("zMinVal");
                  var valMax = document.getElementById("zMaxVal");
                  if (valMin) valMin.textContent = zMinClip.toFixed(1) + "'";
                  if (valMax) valMax.textContent = zMaxClip.toFixed(1) + "'";
                  if (activeRenderer && activeRenderer.updateZClip) activeRenderer.updateZClip();
                }
              }
              state.z_clip = zc;
            }

            if (data.points && state.points.length === 0 && data.points.length > 0) {
              state.points = data.points;
              if (activeRenderer && activeRenderer.initPoints) activeRenderer.initPoints();
            }

            updateStats();
          }
        })
        .catch(function(err) {
          var connPill = document.getElementById("connPill");
          var connText = document.getElementById("connText");
          if (connPill && connText) {
            connPill.className = "conn-pill offline";
            connText.textContent = "Offline";
          }
        });
      }

      setInterval(pollServerState, 1500);

      // =========================================================================
      // THREE.JS WEBGL RENDERER IMPLEMENTATION
      // =========================================================================
      function ThreeStudio(canvas) {
        this.canvas = canvas;
        this.container = canvas.parentElement;
        this.width = this.container.clientWidth;
        this.height = this.container.clientHeight;

        this.scene = new THREE.Scene();
        this.scene.background = new THREE.Color(0x0B0F19);

        this.camera = new THREE.PerspectiveCamera(50, this.width / this.height, 0.1, 3000);
        this.camera.up.set(0, 0, 1); // Native Revit Z-Up!

        this.renderer = new THREE.WebGLRenderer({ canvas: this.canvas, antialias: true, alpha: false });
        this.renderer.setSize(this.width, this.height);
        this.renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));

        // Lights
        var amb = new THREE.AmbientLight(0xFFFFFF, 0.7);
        this.scene.add(amb);
        var dir = new THREE.DirectionalLight(0xFFFFFF, 0.6);
        dir.position.set(50, -50, 80);
        this.scene.add(dir);

        // Ground Grid (in XY Plane)
        var grid = new THREE.GridHelper(100, 50, 0x374151, 0x1F2937);
        grid.rotation.x = Math.PI / 2;
        this.scene.add(grid);

        // Orbit Navigation State
        var b = state.bounds;
        this.target = new THREE.Vector3((b[0]+b[1])/2, (b[2]+b[3])/2, (b[4]+b[5])/2);
        var span = Math.max(Math.abs(b[1]-b[0]), Math.abs(b[3]-b[2]), Math.abs(b[5]-b[4]), 15);
        this.radius = span * 1.8;
        this.yaw = -Math.PI / 4;
        this.pitch = Math.PI / 6;

        this.raycaster = new THREE.Raycaster();
        this.mouseNdc = new THREE.Vector2();

        this.interactiveMeshes = [];
        this.regionMeshMap = {};

        this.initPoints();
        this.initRegions();
        this.initCandidates();
        this.updateCamera();
        this.bindEvents();

        var self = this;
        function animate() {
          requestAnimationFrame(animate);
          self.renderer.render(self.scene, self.camera);
        }
        animate();
      }

      ThreeStudio.prototype.updateCamera = function() {
        var x = this.target.x + this.radius * Math.cos(this.pitch) * Math.cos(this.yaw);
        var y = this.target.y + this.radius * Math.cos(this.pitch) * Math.sin(this.yaw);
        var z = this.target.z + this.radius * Math.sin(this.pitch);
        this.camera.position.set(x, y, z);
        this.camera.lookAt(this.target);
      };

      ThreeStudio.prototype.initPoints = function() {
        if (!state.points || state.points.length === 0) return;
        var count = state.points.length;
        var positions = new Float32Array(count * 3);
        var colors = new Float32Array(count * 3);

        for (var i = 0; i < count; i++) {
          var pt = state.points[i];
          positions[i*3] = pt[0];
          positions[i*3+1] = pt[1];
          positions[i*3+2] = pt[2];

          var c = this.computePointColor(pt, i);
          colors[i*3] = c.r;
          colors[i*3+1] = c.g;
          colors[i*3+2] = c.b;
        }

        var geo = new THREE.BufferGeometry();
        geo.setAttribute("position", new THREE.BufferAttribute(positions, 3));
        geo.setAttribute("color", new THREE.BufferAttribute(colors, 3));

        var mat = new THREE.PointsMaterial({
          size: currentPointSize,
          vertexColors: true,
          sizeAttenuation: true
        });

        this.pointsMesh = new THREE.Points(geo, mat);
        this.scene.add(this.pointsMesh);
      };

      ThreeStudio.prototype.computePointColor = function(pt, idx) {
        var z = pt[2];
        if (currentColorMode === "elevation") {
          var norm = Math.max(0, Math.min(1, (z - zDataMin) / Math.max(0.01, zDataMax - zDataMin)));
          // Color ramp: Blue (0) -> Cyan (0.33) -> Amber (0.66) -> Red (1.0)
          var c = new THREE.Color();
          if (norm < 0.33) c.lerpColors(new THREE.Color(0x3B82F6), new THREE.Color(0x06B6D4), norm / 0.33);
          else if (norm < 0.66) c.lerpColors(new THREE.Color(0x06B6D4), new THREE.Color(0xF59E0B), (norm - 0.33) / 0.33);
          else c.lerpColors(new THREE.Color(0xF59E0B), new THREE.Color(0xEF4444), (norm - 0.66) / 0.34);
          return c;
        } else if (currentColorMode === "action") {
          // Check if point falls inside any region
          for (var i = 0; i < state.cluster_regions.length; i++) {
            var r = state.cluster_regions[i];
            var b = r.bounds;
            if (pt[0] >= b[0] && pt[0] <= b[1] && pt[1] >= b[2] && pt[1] <= b[3] && pt[2] >= b[4] && pt[2] <= b[5]) {
              return new THREE.Color(ACTION_COLORS[r.action] || 0x10B981);
            }
          }
          return new THREE.Color(0x4B5563);
        } else {
          // By Category / Inlier
          if (state.noiseStartIdx !== undefined && state.noiseStartIdx !== null && state.noiseStartIdx >= 0) {
            var isNoise = (idx >= state.noiseStartIdx);
            return new THREE.Color(isNoise ? 0xEF4444 : 0x10B981);
          } else {
            var isExcluded = false;
            if (state.cluster_regions && state.cluster_regions.length) {
              for (var i = 0; i < state.cluster_regions.length; i++) {
                var r = state.cluster_regions[i];
                if (r.action === "Exclude" || r.action_mode === "Exclude") {
                  var b = r.bounds;
                  if (b && pt[0] >= b[0] && pt[0] <= b[1] && pt[1] >= b[2] && pt[1] <= b[3] && pt[2] >= b[4] && pt[2] <= b[5]) {
                    isExcluded = true;
                    break;
                  }
                }
              }
            }
            return new THREE.Color(isExcluded ? 0x6B7280 : 0x10B981);
          }
        }
      };

      ThreeStudio.prototype.updateColors = function() {
        if (!this.pointsMesh) return;
        var colors = this.pointsMesh.geometry.attributes.color.array;
        for (var i = 0; i < state.points.length; i++) {
          var pt = state.points[i];
          var c = this.computePointColor(pt, i);
          colors[i*3] = c.r;
          colors[i*3+1] = c.g;
          colors[i*3+2] = c.b;
        }
        this.pointsMesh.geometry.attributes.color.needsUpdate = true;
      };

      ThreeStudio.prototype.updatePointSize = function(sz) {
        if (this.pointsMesh) this.pointsMesh.material.size = sz;
      };

      ThreeStudio.prototype.updateZClip = function() {
        if (this.pointsMesh) {
          var pos = this.pointsMesh.geometry.attributes.position.array;
          for (var i = 0; i < state.points.length; i++) {
            var z = state.points[i][2];
            // Hide points outside Z-clip by sending to NaN or distance
            if (z < zMinClip || z > zMaxClip) {
              pos[i*3+2] = -9999.0;
            } else {
              pos[i*3+2] = z;
            }
          }
          this.pointsMesh.geometry.attributes.position.needsUpdate = true;
        }

        // Check regions and candidate meshes Z-clip visibility
        if (this.regionGroup) {
          for (var rIdx = 0; rIdx < this.regionGroup.children.length; rIdx++) {
            var rObj = this.regionGroup.children[rIdx];
            var rData = rObj.userData && rObj.userData.region;
            if (rData && rData.bounds) {
              var rZMin = rData.bounds[4];
              var rZMax = rData.bounds[5];
              rObj.visible = !(rZMax < zMinClip || rZMin > zMaxClip);
            }
          }
        }

        if (this.candidateGroup) {
          for (var cIdx = 0; cIdx < this.candidateGroup.children.length; cIdx++) {
            var cObj = this.candidateGroup.children[cIdx];
            var ud = cObj.userData || {};
            if (ud.baseZ !== undefined && ud.topZ !== undefined) {
              cObj.visible = !(ud.topZ < zMinClip || ud.baseZ > zMaxClip);
            }
          }
        }
      };

      ThreeStudio.prototype.initRegions = function() {
        this.regionGroup = new THREE.Group();
        this.scene.add(this.regionGroup);
        this.syncRegions();
      };

      ThreeStudio.prototype.syncRegions = function() {
        // Clear previous region meshes
        while (this.regionGroup.children.length > 0) {
          var obj = this.regionGroup.children[0];
          this.regionGroup.remove(obj);
        }
        this.interactiveMeshes = this.interactiveMeshes.filter(function(m) {
          return m.userData && m.userData.type !== "region";
        });
        this.regionMeshMap = {};

        for (var i = 0; i < state.cluster_regions.length; i++) {
          var r = state.cluster_regions[i];
          var b = r.bounds || [0,0,0,0,0,0];
          var dx = Math.max(0.2, Math.abs(b[1] - b[0]));
          var dy = Math.max(0.2, Math.abs(b[3] - b[2]));
          var dz = Math.max(0.2, Math.abs(b[5] - b[4]));
          var cx = (b[0] + b[1]) / 2;
          var cy = (b[2] + b[3]) / 2;
          var cz = (b[4] + b[5]) / 2;

          var boxGeo = new THREE.BoxGeometry(dx, dy, dz);
          var hex = ACTION_COLORS[r.action] || "#10B981";
          var color = new THREE.Color(hex);

          // Translucent fill mesh
          var meshMat = new THREE.MeshBasicMaterial({
            color: color,
            transparent: true,
            opacity: 0.18,
            depthWrite: false
          });
          var mesh = new THREE.Mesh(boxGeo, meshMat);
          mesh.position.set(cx, cy, cz);
          mesh.userData = { type: "region", region: r };

          // High-contrast wireframe cage
          var edges = new THREE.EdgesGeometry(boxGeo);
          var lineMat = new THREE.LineBasicMaterial({ color: color, linewidth: 2 });
          var wire = new THREE.LineSegments(edges, lineMat);
          mesh.add(wire);

          this.regionGroup.add(mesh);
          this.interactiveMeshes.push(mesh);
          this.regionMeshMap[r.region_id] = mesh;
        }
      };

      ThreeStudio.prototype.syncSelection = function() {
        for (var regId in this.regionMeshMap) {
          var m = this.regionMeshMap[regId];
          var isSel = (selectedRegionIds.indexOf(regId) !== -1);
          if (m.children.length > 0) {
            m.children[0].material.color.set(isSel ? 0x06B6D4 : (ACTION_COLORS[m.userData.region.action] || 0x10B981));
          }
        }
      };

      ThreeStudio.prototype.initCandidates = function() {
        this.candidateGroup = new THREE.Group();
        this.scene.add(this.candidateGroup);
        this.syncCandidates();
      };

      ThreeStudio.prototype.syncCandidates = function() {
        while (this.candidateGroup.children.length > 0) {
          this.candidateGroup.remove(this.candidateGroup.children[0]);
        }
        this.interactiveMeshes = this.interactiveMeshes.filter(function(m) {
          return m.userData && m.userData.type === "region";
        });

        // Walls
        for (var i = 0; i < state.walls.length; i++) {
          var w = state.walls[i];
          var s = w.start_point || w.start || [0,0,0];
          var e = w.end_point || w.end || [1,1,0];
          var h = (typeof w.height_ft === "number") ? w.height_ft : ((typeof w.height === "number") ? w.height : 10.0);
          var th = (typeof w.thickness_ft === "number") ? w.thickness_ft : ((typeof w.thickness === "number") ? w.thickness : 0.5);
          var bo = (typeof w.base_offset_ft === "number") ? w.base_offset_ft : ((typeof w.base_offset === "number") ? w.base_offset : 0.0);
          var baseZ = (s[2] !== undefined && s[2] !== null) ? s[2] : ((typeof w.base_elevation_ft === "number") ? w.base_elevation_ft : ((typeof w.elevation_ft === "number") ? w.elevation_ft : 0.0));

          var dx = e[0] - s[0];
          var dy = e[1] - s[1];
          var len = Math.sqrt(dx*dx + dy*dy);
          if (len < 0.05) continue;
          var angle = Math.atan2(dy, dx);

          var wGeo = new THREE.BoxGeometry(len, th, h);
          var isChecked = (w.checked !== false && w.is_checked !== false);
          var wMat = new THREE.MeshStandardMaterial({
            color: isChecked ? 0xF97316 : 0x4B5563,
            transparent: true,
            opacity: isChecked ? 0.65 : 0.2
          });
          var wMesh = new THREE.Mesh(wGeo, wMat);
          var centerZ = baseZ + bo + h / 2;
          wMesh.position.set((s[0]+e[0])/2, (s[1]+e[1])/2, centerZ);
          wMesh.rotation.z = angle;
          wMesh.userData = { type: "wall", wall: w, baseZ: baseZ + bo, topZ: baseZ + bo + h };

          var wEdges = new THREE.LineSegments(new THREE.EdgesGeometry(wGeo), new THREE.LineBasicMaterial({ color: isChecked ? 0xFFFFFF : 0x6B7280 }));
          wMesh.add(wEdges);

          this.candidateGroup.add(wMesh);
          this.interactiveMeshes.push(wMesh);
        }

        // Helper to render planar floor/ceiling candidates
        var self = this;
        function addPlanarCandidate(list, catType, hexColor) {
          if (!list || list.length === 0) return;
          for (var j = 0; j < list.length; j++) {
            var item = list[j];
            var elev = (typeof item.base_elevation_ft === "number") ? item.base_elevation_ft :
                       ((typeof item.elevation_ft === "number") ? item.elevation_ft :
                       ((typeof item.elevation === "number") ? item.elevation : 0.0));
            var thick = (typeof item.thickness_ft === "number") ? item.thickness_ft :
                        ((typeof item.thickness === "number") ? item.thickness : 0.5);
            var isChecked = (item.checked !== false && item.is_checked !== false);

            var polyPts = [];
            if (item.boundary && Array.isArray(item.boundary) && item.boundary.length >= 3) {
              for (var bi = 0; bi < item.boundary.length; bi++) {
                var bp = item.boundary[bi];
                polyPts.push(new THREE.Vector2(bp[0], bp[1]));
              }
            } else if (item.bounds && item.bounds.length >= 4) {
              var b = item.bounds;
              polyPts.push(new THREE.Vector2(b[0], b[2]));
              polyPts.push(new THREE.Vector2(b[1], b[2]));
              polyPts.push(new THREE.Vector2(b[1], b[3]));
              polyPts.push(new THREE.Vector2(b[0], b[3]));
            }

            if (polyPts.length < 3) continue;

            // Wireframe loop
            var line3Pts = [];
            for (var pi = 0; pi < polyPts.length; pi++) {
              line3Pts.push(new THREE.Vector3(polyPts[pi].x, polyPts[pi].y, elev));
            }
            line3Pts.push(new THREE.Vector3(polyPts[0].x, polyPts[0].y, elev));
            var loopGeo = new THREE.BufferGeometry().setFromPoints(line3Pts);
            var loopMat = new THREE.LineBasicMaterial({
              color: isChecked ? hexColor : 0x4B5563,
              linewidth: isChecked ? 2 : 1
            });
            var loopLine = new THREE.Line(loopGeo, loopMat);

            // ShapeGeometry for pickable transparent surface
            var shape = new THREE.Shape(polyPts);
            var shapeGeo = new THREE.ShapeGeometry(shape);
            var fillMat = new THREE.MeshBasicMaterial({
              color: hexColor,
              transparent: true,
              opacity: isChecked ? 0.22 : 0.05,
              side: THREE.DoubleSide,
              depthWrite: false
            });
            var slabMesh = new THREE.Mesh(shapeGeo, fillMat);
            slabMesh.position.z = elev;
            slabMesh.userData = { type: catType, item: item, baseZ: elev - thick, topZ: elev + thick };
            if (catType === "floor") slabMesh.userData.floor = item;
            if (catType === "ceiling") slabMesh.userData.ceiling = item;
            slabMesh.add(loopLine);

            self.candidateGroup.add(slabMesh);
            self.interactiveMeshes.push(slabMesh);
          }
        }

        // Render Floors (Teal #0D9488) & Ceilings (Violet #8B5CF6)
        addPlanarCandidate(state.floors, "floor", 0x0D9488);
        addPlanarCandidate(state.ceilings, "ceiling", 0x8B5CF6);
      };

      ThreeStudio.prototype.setPreset = function(preset) {
        var b = state.bounds;
        this.target.set((b[0]+b[1])/2, (b[2]+b[3])/2, (b[4]+b[5])/2);
        var span = Math.max(Math.abs(b[1]-b[0]), Math.abs(b[3]-b[2]), Math.abs(b[5]-b[4]), 15);
        this.radius = span * 1.8;

        if (preset === "iso") {
          this.yaw = -Math.PI / 4;
          this.pitch = Math.PI / 6;
        } else if (preset === "top") {
          this.yaw = 0;
          this.pitch = Math.PI / 2 - 0.001;
        } else if (preset === "front") {
          this.yaw = -Math.PI / 2;
          this.pitch = 0.001;
        } else {
          this.yaw = -Math.PI / 4;
          this.pitch = Math.PI / 6;
        }
        this.updateCamera();
      };

      ThreeStudio.prototype.bindEvents = function() {
        var self = this;
        var canvas = this.canvas;
        var isDown = false;
        var startX = 0, startY = 0;
        var curX = 0, curY = 0;
        var mouseButton = 0;
        var marqueeBox = document.getElementById("marqueeBox");
        var tooltip = document.getElementById("hoverTooltip");

        canvas.addEventListener("mousedown", function(ev) {
          isDown = true;
          isInteracting = true;
          mouseButton = ev.button;
          startX = ev.clientX;
          startY = ev.clientY;
          curX = startX;
          curY = startY;

          var rect = canvas.getBoundingClientRect();
          var isShift = ev.shiftKey || (currentInteractionMode === "marquee");
          var isAlt = ev.altKey || (currentInteractionMode === "draw_box");

          if ((isShift || isAlt) && mouseButton === 0) {
            var localStartX = startX - rect.left;
            var localStartY = startY - rect.top;
            marqueeBox.style.left = localStartX + "px";
            marqueeBox.style.top = localStartY + "px";
            marqueeBox.style.width = "0px";
            marqueeBox.style.height = "0px";
            marqueeBox.style.border = isAlt ? "2px dashed #EF4444" : "2px dashed #06B6D4";
            marqueeBox.style.background = isAlt ? "rgba(239, 68, 68, 0.18)" : "rgba(6, 182, 212, 0.18)";
            marqueeBox.style.display = "block";
          }
        });

        window.addEventListener("mousemove", function(ev) {
          var rect = canvas.getBoundingClientRect();
          var mx = ev.clientX - rect.left;
          var my = ev.clientY - rect.top;
          self.mouseNdc.x = (mx / rect.width) * 2 - 1;
          self.mouseNdc.y = -(my / rect.height) * 2 + 1;

          if (isDown) {
            var dx = ev.clientX - curX;
            var dy = ev.clientY - curY;
            curX = ev.clientX;
            curY = ev.clientY;

            var isShift = ev.shiftKey || (currentInteractionMode === "marquee");
            var isAlt = ev.altKey || (currentInteractionMode === "draw_box");

            if ((isShift || isAlt) && mouseButton === 0) {
              var left = Math.min(startX, curX) - rect.left;
              var top = Math.min(startY, curY) - rect.top;
              var w = Math.abs(curX - startX);
              var h = Math.abs(curY - startY);
              marqueeBox.style.left = left + "px";
              marqueeBox.style.top = top + "px";
              marqueeBox.style.width = w + "px";
              marqueeBox.style.height = h + "px";
              marqueeBox.style.border = isAlt ? "2px dashed #EF4444" : "2px dashed #06B6D4";
              marqueeBox.style.background = isAlt ? "rgba(239, 68, 68, 0.18)" : "rgba(6, 182, 212, 0.18)";
              marqueeBox.style.display = "block";
              return;
            }

            if (mouseButton === 0 && !isAlt) {
              // Orbit Rotate
              self.yaw += dx * 0.008;
              self.pitch = Math.max(-Math.PI/2 + 0.05, Math.min(Math.PI/2 - 0.05, self.pitch + dy * 0.008));
              self.updateCamera();
            } else if (mouseButton === 1 || mouseButton === 2) {
              // Pan
              var fwd = new THREE.Vector3();
              self.camera.getWorldDirection(fwd);
              var right = new THREE.Vector3().crossVectors(fwd, self.camera.up).normalize();
              var up = new THREE.Vector3().crossVectors(right, fwd).normalize();

              var panScale = self.radius * 0.0015;
              self.target.addScaledVector(right, -dx * panScale);
              self.target.addScaledVector(up, dy * panScale);
              self.updateCamera();
            }
          } else {
            // Hover Raycast
            self.raycaster.setFromCamera(self.mouseNdc, self.camera);
            var hits = self.raycaster.intersectObjects(self.interactiveMeshes, false);
            if (hits.length > 0) {
              var hit = hits[0].object.userData;
              canvas.style.cursor = "pointer";
              tooltip.style.left = (ev.clientX - rect.left + 14) + "px";
              tooltip.style.top = (ev.clientY - rect.top + 14) + "px";
              tooltip.style.display = "block";

              if (hit.type === "region") {
                var r = hit.region;
                var b = r.bounds || [0,0,0,0,0,0];
                var dx = Math.abs(b[1] - b[0]).toFixed(1);
                var dy = Math.abs(b[3] - b[2]).toFixed(1);
                var dz = Math.abs(b[5] - b[4]).toFixed(1);
                tooltip.innerHTML = '<div class="tip-title">' + r.name + '<span class="tip-pill" style="background:' + (ACTION_COLORS[r.action] || "#10B981") + '; color:#FFF">' + r.action + '</span></div>' +
                                    '<div class="tip-detail">Classification: <b>' + r.classification + '</b></div>' +
                                    '<div class="tip-detail">Dimensions: ' + dx + "' x " + dy + "' x " + dz + "'</div>' +
                                    '<div class="tip-detail">Points: ' + (r.point_count || 0).toLocaleString() + '</div>' +
                                    '<div class="tip-hint">Click to cycle: Include &rarr; Exclude &rarr; EquipmentBox</div>';
              } else if (hit.type === "wall") {
                var w = hit.wall;
                var isChecked = (w.checked !== false && w.is_checked !== false);
                tooltip.innerHTML = '<div class="tip-title">Candidate Wall<span class="tip-pill" style="background:#F97316; color:#FFF">' + (isChecked ? "Checked" : "Unchecked") + '</span></div>' +
                                    '<div class="tip-detail">Confidence: ' + (w.confidence || 85).toFixed(0) + '%</div>' +
                                    '<div class="tip-detail">Subcategory: ' + (w.wall_subcategory || "Full Walls") + '</div>' +
                                    '<div class="tip-hint">Click to toggle checked baking state</div>';
              } else if (hit.type === "floor" || hit.type === "ceiling") {
                var itm = hit.floor || hit.ceiling || hit.item || {};
                var isFl = (hit.type === "floor");
                var isChecked = (itm.checked !== false && itm.is_checked !== false);
                var elevFt = (typeof itm.base_elevation_ft === "number") ? itm.base_elevation_ft :
                             ((typeof itm.elevation_ft === "number") ? itm.elevation_ft :
                             ((typeof itm.elevation === "number") ? itm.elevation : 0.0));
                tooltip.innerHTML = '<div class="tip-title">Candidate ' + (isFl ? 'Floor' : 'Ceiling') + '<span class="tip-pill" style="background:' + (isFl ? '#0D9488' : '#8B5CF6') + '; color:#FFF">' + (isChecked ? "Checked" : "Unchecked") + '</span></div>' +
                                    '<div class="tip-detail">Elevation: ' + elevFt.toFixed(2) + ' ft</div>' +
                                    '<div class="tip-detail">Confidence: ' + (itm.confidence || 85).toFixed(0) + '%</div>' +
                                    '<div class="tip-hint">Click to toggle checked baking state</div>';
              }
            } else {
              canvas.style.cursor = isDown ? "grabbing" : "grab";
              tooltip.style.display = "none";
            }
          }
        });

        window.addEventListener("mouseup", function(ev) {
          if (!isDown) return;
          isDown = false;
          isInteracting = false;
          marqueeBox.style.display = "none";

          var distDrag = Math.sqrt(Math.pow(curX - startX, 2) + Math.pow(curY - startY, 2));
          var isShift = ev.shiftKey || (currentInteractionMode === "marquee");
          var isAlt = ev.altKey || (currentInteractionMode === "draw_box");

          if (isShift && distDrag > 10) {
            // Screen Marquee Selection
            var minSX = Math.min(startX, curX);
            var maxSX = Math.max(startX, curX);
            var minSY = Math.min(startY, curY);
            var maxSY = Math.max(startY, curY);

            selectedRegionIds = [];
            var rect = canvas.getBoundingClientRect();
            for (var i = 0; i < state.cluster_regions.length; i++) {
              var r = state.cluster_regions[i];
              var b = r.bounds;
              var cWorld = new THREE.Vector3((b[0]+b[1])/2, (b[2]+b[3])/2, (b[4]+b[5])/2);
              cWorld.project(self.camera);

              var sx = (cWorld.x + 1) * rect.width / 2 + rect.left;
              var sy = (-cWorld.y + 1) * rect.height / 2 + rect.top;

              if (sx >= minSX && sx <= maxSX && sy >= minSY && sy <= maxSY) {
                selectedRegionIds.push(r.region_id);
              }
            }

            if (selectedRegionIds.length > 0) {
              document.getElementById("marqueeHud").style.display = "flex";
              document.getElementById("marqueeHudText").textContent = selectedRegionIds.length + " regions selected";
              self.syncSelection();
              renderRegionList();
            }
            return;
          }

          if (isAlt && distDrag > 15) {
            // Unproject start and end points onto ground plane
            var plane = new THREE.Plane(new THREE.Vector3(0, 0, 1), -(zMinClip + zMaxClip) / 2);
            var rect = canvas.getBoundingClientRect();

            var ndcStart = new THREE.Vector2(((startX - rect.left)/rect.width)*2 - 1, -((startY - rect.top)/rect.height)*2 + 1);
            var ndcEnd = new THREE.Vector2(((curX - rect.left)/rect.width)*2 - 1, -((curY - rect.top)/rect.height)*2 + 1);

            var ray1 = new THREE.Raycaster(); ray1.setFromCamera(ndcStart, self.camera);
            var ray2 = new THREE.Raycaster(); ray2.setFromCamera(ndcEnd, self.camera);

            var pt1 = new THREE.Vector3(); ray1.ray.intersectPlane(plane, pt1);
            var pt2 = new THREE.Vector3(); ray2.ray.intersectPlane(plane, pt2);

            if (pt1 && pt2) {
              var minX = Math.min(pt1.x, pt2.x);
              var maxX = Math.max(pt1.x, pt2.x);
              var minY = Math.min(pt1.y, pt2.y);
              var maxY = Math.max(pt1.y, pt2.y);

              var newReg = {
                region_id: "REG_CUSTOM_" + Date.now().toString().slice(-4),
                name: "User Exclude Box " + (state.cluster_regions.length + 1),
                classification: "User Drawn Region",
                action: "Exclude",
                bounds: [minX, maxX, minY, maxY, zMinClip, zMaxClip],
                point_count: 0
              };
              state.cluster_regions.push(newReg);
              self.syncRegions();
              renderRegionList();
              updateStats();

              sendCommand({
                cmd: "add_custom_region",
                bounds: newReg.bounds,
                action_mode: "Exclude"
              });
              showToast("Custom Exclude Box added");
            }
            return;
          }

          // Single Click Toggle
          if (distDrag < 6 && mouseButton === 0) {
            self.raycaster.setFromCamera(self.mouseNdc, self.camera);
            var hits = self.raycaster.intersectObjects(self.interactiveMeshes, false);
            if (hits.length > 0) {
              var hit = hits[0].object.userData;
              if (hit.type === "region") {
                cycleRegionAction(hit.region.region_id);
              } else if (hit.type === "wall") {
                toggleCandidateChecked(hit.wall.uid, !(hit.wall.checked !== false && hit.wall.is_checked !== false));
              } else if (hit.type === "floor" || hit.type === "ceiling") {
                var itm = hit.floor || hit.ceiling || hit.item;
                if (itm && itm.uid) {
                  toggleCandidateChecked(itm.uid, !(itm.checked !== false && itm.is_checked !== false));
                }
              }
            }
          }
        });

        canvas.addEventListener("wheel", function(ev) {
          ev.preventDefault();
          self.radius = Math.max(2.0, Math.min(300.0, self.radius + ev.deltaY * 0.05));
          self.updateCamera();
        }, { passive: false });

        window.addEventListener("resize", function() {
          self.width = self.container.clientWidth;
          self.height = self.container.clientHeight;
          self.camera.aspect = self.width / self.height;
          self.camera.updateProjectionMatrix();
          self.renderer.setSize(self.width, self.height);
        });
      };

      // =========================================================================
      // FALLBACK HARDWARE-FRIENDLY HTML5 2D/3D CANVAS ORBIT RENDERER
      // (Used when Three.js is unavailable in air-gapped / offline environments)
      // =========================================================================
      function FallbackStudio(canvas) {
        this.canvas = canvas;
        this.ctx = canvas.getContext("2d");
        this.container = canvas.parentElement;
        this.width = this.container.clientWidth;
        this.height = this.container.clientHeight;
        this.canvas.width = this.width;
        this.canvas.height = this.height;

        var b = state.bounds;
        this.center = [(b[0]+b[1])/2, (b[2]+b[3])/2, (b[4]+b[5])/2];
        this.yaw = -Math.PI / 4;
        this.pitch = Math.PI / 6;
        var span = Math.max(Math.abs(b[1]-b[0]), Math.abs(b[3]-b[2]), Math.abs(b[5]-b[4]), 15);
        this.distance = span * 1.8;

        this.bindEvents();
        this.render();
      }

      FallbackStudio.prototype.project = function(x, y, z) {
        var dx = x - this.center[0];
        var dy = y - this.center[1];
        var dz = z - this.center[2];

        // Yaw around Z
        var cosY = Math.cos(this.yaw), sinY = Math.sin(this.yaw);
        var rx = dx * cosY - dy * sinY;
        var ry = dx * sinY + dy * cosY;

        // Pitch around X'
        var cosP = Math.cos(this.pitch), sinP = Math.sin(this.pitch);
        var rz = dz * cosP - ry * sinP;
        var depth = dz * sinP + ry * cosP + this.distance;
        if (depth < 0.1) depth = 0.1;

        var fov = (this.height * 0.85) / depth;
        var sx = this.width / 2 + rx * fov;
        var sy = this.height / 2 - rz * fov;
        return { x: sx, y: sy, depth: depth };
      };

      FallbackStudio.prototype.render = function() {
        var ctx = this.ctx;
        ctx.fillStyle = "#0B0F19";
        ctx.fillRect(0, 0, this.width, this.height);

        // Ground Grid
        ctx.strokeStyle = "#1F2937";
        ctx.lineWidth = 1;
        for (var gx = -40; gx <= 40; gx += 10) {
          var p1 = this.project(gx, -40, 0);
          var p2 = this.project(gx, 40, 0);
          ctx.beginPath();
          ctx.moveTo(p1.x, p1.y);
          ctx.lineTo(p2.x, p2.y);
          ctx.stroke();
        }
        for (var gy = -40; gy <= 40; gy += 10) {
          var p1 = this.project(-40, gy, 0);
          var p2 = this.project(40, gy, 0);
          ctx.beginPath();
          ctx.moveTo(p1.x, p1.y);
          ctx.lineTo(p2.x, p2.y);
          ctx.stroke();
        }

        // Points
        if (state.points && state.points.length > 0) {
          for (var i = 0; i < state.points.length; i++) {
            var pt = state.points[i];
            if (pt[2] < zMinClip || pt[2] > zMaxClip) continue;

            var pr = this.project(pt[0], pt[1], pt[2]);
            if (pr.x < -10 || pr.x > this.width + 10 || pr.y < -10 || pr.y > this.height + 10) continue;

            var col = "#10B981";
            if (currentColorMode === "elevation") {
              var norm = Math.max(0, Math.min(1, (pt[2] - zDataMin) / Math.max(0.01, zDataMax - zDataMin)));
              col = norm < 0.5 ? "#3B82F6" : "#EF4444";
            }
            ctx.fillStyle = col;
            ctx.fillRect(pr.x - currentPointSize/2, pr.y - currentPointSize/2, currentPointSize, currentPointSize);
          }
        }

        // Regions
        for (var rIdx = 0; rIdx < state.cluster_regions.length; rIdx++) {
          var r = state.cluster_regions[rIdx];
          var b = r.bounds || [0,0,0,0,0,0];
          var isSel = (selectedRegionIds.indexOf(r.region_id) !== -1);
          var hex = isSel ? "#06B6D4" : (ACTION_COLORS[r.action] || "#10B981");

          // 8 Bounding Box Corners
          var c0 = this.project(b[0], b[2], b[4]);
          var c1 = this.project(b[1], b[2], b[4]);
          var c2 = this.project(b[1], b[3], b[4]);
          var c3 = this.project(b[0], b[3], b[4]);
          var c4 = this.project(b[0], b[2], b[5]);
          var c5 = this.project(b[1], b[2], b[5]);
          var c6 = this.project(b[1], b[3], b[5]);
          var c7 = this.project(b[0], b[3], b[5]);

          ctx.strokeStyle = hex;
          ctx.lineWidth = isSel ? 3 : 2;

          // Bottom & Top loops
          ctx.beginPath();
          ctx.moveTo(c0.x, c0.y); ctx.lineTo(c1.x, c1.y); ctx.lineTo(c2.x, c2.y); ctx.lineTo(c3.x, c3.y); ctx.closePath();
          ctx.stroke();

          ctx.beginPath();
          ctx.moveTo(c4.x, c4.y); ctx.lineTo(c5.x, c5.y); ctx.lineTo(c6.x, c6.y); ctx.lineTo(c7.x, c7.y); ctx.closePath();
          ctx.stroke();

          // 4 Vertical Pillars
          ctx.beginPath();
          ctx.moveTo(c0.x, c0.y); ctx.lineTo(c4.x, c4.y);
          ctx.moveTo(c1.x, c1.y); ctx.lineTo(c5.x, c5.y);
          ctx.moveTo(c2.x, c2.y); ctx.lineTo(c6.x, c6.y);
          ctx.moveTo(c3.x, c3.y); ctx.lineTo(c7.x, c7.y);
          ctx.stroke();

          // Region label
          ctx.fillStyle = hex;
          ctx.font = "bold 11px sans-serif";
          ctx.fillText(r.name, c4.x + 4, c4.y - 4);
        }

        // Candidate Walls
        if (state.walls && state.walls.length > 0) {
          for (var wi = 0; wi < state.walls.length; wi++) {
            var w = state.walls[wi];
            var s = w.start_point || w.start || [0, 0, 0];
            var e = w.end_point || w.end || [1, 1, 0];
            var baseZ = (s[2] !== undefined && s[2] !== null) ? s[2] : ((typeof w.base_elevation_ft === "number") ? w.base_elevation_ft : 0.0);
            var h = (typeof w.height_ft === "number") ? w.height_ft : ((typeof w.height === "number") ? w.height : 10.0);
            if (baseZ + h < zMinClip || baseZ > zMaxClip) continue;

            var pStart = this.project(s[0], s[1], baseZ + h / 2);
            var pEnd = this.project(e[0], e[1], baseZ + h / 2);
            var isChecked = (w.checked !== false && w.is_checked !== false);
            ctx.strokeStyle = isChecked ? "#F97316" : "#4B5563";
            ctx.lineWidth = isChecked ? 3 : 1;
            ctx.beginPath();
            ctx.moveTo(pStart.x, pStart.y);
            ctx.lineTo(pEnd.x, pEnd.y);
            ctx.stroke();
          }
        }

        // Candidate Slabs (Teal) & Ceilings (Violet)
        var self = this;
        function renderFallbackPlanar(list, color) {
          if (!list || list.length === 0) return;
          for (var li = 0; li < list.length; li++) {
            var itm = list[li];
            var elev = (typeof itm.base_elevation_ft === "number") ? itm.base_elevation_ft :
                       ((typeof itm.elevation_ft === "number") ? itm.elevation_ft :
                       ((typeof itm.elevation === "number") ? itm.elevation : 0.0));
            if (elev < zMinClip || elev > zMaxClip) continue;
            var poly = itm.boundary || [];
            if (poly.length < 3 && itm.bounds && itm.bounds.length >= 4) {
              poly = [[itm.bounds[0], itm.bounds[2]], [itm.bounds[1], itm.bounds[2]], [itm.bounds[1], itm.bounds[3]], [itm.bounds[0], itm.bounds[3]]];
            }
            if (poly.length < 3) continue;
            var isChecked = (itm.checked !== false && itm.is_checked !== false);
            ctx.strokeStyle = isChecked ? color : "#4B5563";
            ctx.lineWidth = isChecked ? 2 : 1;
            ctx.beginPath();
            var p0 = self.project(poly[0][0], poly[0][1], elev);
            ctx.moveTo(p0.x, p0.y);
            for (var pi = 1; pi < poly.length; pi++) {
              var pp = self.project(poly[pi][0], poly[pi][1], elev);
              ctx.lineTo(pp.x, pp.y);
            }
            ctx.closePath();
            ctx.stroke();
          }
        }
        renderFallbackPlanar(state.floors, "#0D9488");
        renderFallbackPlanar(state.ceilings, "#8B5CF6");
      };

      FallbackStudio.prototype.updateColors = function() { this.render(); };
      FallbackStudio.prototype.updatePointSize = function() { this.render(); };
      FallbackStudio.prototype.updateZClip = function() { this.render(); };
      FallbackStudio.prototype.syncRegions = function() { this.render(); };
      FallbackStudio.prototype.syncSelection = function() { this.render(); };
      FallbackStudio.prototype.syncCandidates = function() { this.render(); };

      FallbackStudio.prototype.setPreset = function(p) {
        if (p === "iso") { this.yaw = -Math.PI / 4; this.pitch = Math.PI / 6; }
        else if (p === "top") { this.yaw = 0; this.pitch = Math.PI / 2 - 0.001; }
        else if (p === "front") { this.yaw = -Math.PI / 2; this.pitch = 0.001; }
        else { this.yaw = -Math.PI / 4; this.pitch = Math.PI / 6; }
        this.render();
      };

      FallbackStudio.prototype.bindEvents = function() {
        var self = this;
        var canvas = this.canvas;
        var isDown = false;
        var startX = 0, startY = 0;
        var curX = 0, curY = 0;

        canvas.addEventListener("mousedown", function(ev) {
          isDown = true;
          isInteracting = true;
          startX = ev.clientX;
          startY = ev.clientY;
          curX = startX;
          curY = startY;
        });

        window.addEventListener("mousemove", function(ev) {
          if (!isDown) return;
          var dx = ev.clientX - curX;
          var dy = ev.clientY - curY;
          curX = ev.clientX;
          curY = ev.clientY;

          self.yaw += dx * 0.008;
          self.pitch = Math.max(-Math.PI/2 + 0.05, Math.min(Math.PI/2 - 0.05, self.pitch + dy * 0.008));
          self.render();
        });

        window.addEventListener("mouseup", function(ev) {
          if (!isDown) return;
          isDown = false;
          isInteracting = false;
          var dist = Math.sqrt(Math.pow(curX - startX, 2) + Math.pow(curY - startY, 2));
          if (dist < 5 && state.cluster_regions.length > 0) {
            cycleRegionAction(state.cluster_regions[0].region_id);
          }
        });

        canvas.addEventListener("wheel", function(ev) {
          ev.preventDefault();
          self.distance = Math.max(5.0, self.distance + ev.deltaY * 0.05);
          self.render();
        }, { passive: false });
      };

      // =========================================================================
      // BOOTSTRAP STUDIO
      // =========================================================================
      var canvas = document.getElementById("studioCanvas");
      initControls();

      if (typeof THREE !== "undefined") {
        document.getElementById("engineBadge").textContent = "WebGL (Three.js)";
        activeRenderer = new ThreeStudio(canvas);
      } else {
        document.getElementById("engineBadge").textContent = "Canvas 2D/3D (Fallback)";
        activeRenderer = new FallbackStudio(canvas);
      }

      showToast("Scan-to-BIM Studio ready");
    })();
  </script>
</body>
</html>"""


def generate_studio_html(initial_state_dict=None, api_base_url=""):
    """
    Generates a standalone HTML5 string for the Scan-to-BIM WebGL 3D Studio.

    Args:
        initial_state_dict (dict, optional): Point cloud, regions, candidate walls/slabs data.
        api_base_url (str, optional): Base URL for API calls (e.g. "http://127.0.0.1:port").

    Returns:
        str: Fully self-contained HTML5 page.
    """
    if initial_state_dict is None:
        initial_state_dict = {}

    state_json = json.dumps(initial_state_dict).replace("</", "<\\/")
    base_url_clean = str(api_base_url or "").rstrip("/")

    html = STUDIO_HTML_TEMPLATE
    html = html.replace("__INITIAL_STATE_JSON__", state_json)
    html = html.replace("__API_BASE_URL__", base_url_clean)
    return html


# -----------------------------------------------------------------------------
# Embedded HTTP Micro-Server & Command Protocol
# -----------------------------------------------------------------------------

class _ThreadedHTTPServer(ThreadingMixIn, HTTPServer):
    """Multi-threaded HTTP Server supporting non-blocking concurrent requests."""
    daemon_threads = True
    allow_reuse_address = True


class _StudioRequestHandler(BaseHTTPRequestHandler):
    """HTTP Request Handler dispatching /api/state and /api/command with CORS."""

    def log_message(self, format_str, *args):
        """Suppresses noisy standard console request logging."""
        pass

    def _send_cors_headers(self):
        """Sends permissive CORS headers for web client integration."""
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization, X-Requested-With")

    def do_OPTIONS(self):
        """Responds to CORS pre-flight requests."""
        try:
            self.send_response(204)
            self._send_cors_headers()
            self.send_header("Content-Length", "0")
            self.end_headers()
        except _SOCKET_ERRORS:
            pass

    def do_GET(self):
        """Handles page retrieval and state queries."""
        try:
            path = self.path.split("?")[0]
            studio = getattr(self.server, "studio_server", None)

            if path in ("", "/", "/index.html"):
                state = studio.get_state() if studio else {}
                html_str = generate_studio_html(initial_state_dict=state, api_base_url="")
                body_bytes = _to_bytes(html_str)

                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body_bytes)))
                self._send_cors_headers()
                self.end_headers()
                self.wfile.write(body_bytes)

            elif path == "/api/state":
                state = studio.get_state() if studio else {}
                json_str = json.dumps(state)
                body_bytes = _to_bytes(json_str)

                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(body_bytes)))
                self._send_cors_headers()
                self.end_headers()
                self.wfile.write(body_bytes)

            else:
                self.send_response(404)
                self._send_cors_headers()
                self.end_headers()

        except _SOCKET_ERRORS:
            pass
        except Exception as ex:
            try:
                err_dict = {"status": "error", "message": str(ex)}
                err_bytes = _to_bytes(json.dumps(err_dict))
                self.send_response(500)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(err_bytes)))
                self._send_cors_headers()
                self.end_headers()
                self.wfile.write(err_bytes)
            except Exception:
                pass

    def do_POST(self):
        """Handles command dispatch from 3D studio client."""
        try:
            path = self.path.split("?")[0]
            studio = getattr(self.server, "studio_server", None)

            if path == "/api/command":
                length = int(self.headers.get("Content-Length", 0) or 0)
                raw_bytes = self.rfile.read(length)
                text_data = _to_str(raw_bytes)
                cmd_dict = json.loads(text_data) if text_data else {}

                resp = studio.handle_command(cmd_dict) if studio else {"status": "ok"}
                if not isinstance(resp, dict):
                    resp = {"status": "ok", "result": resp}

                json_str = json.dumps(resp)
                body_bytes = _to_bytes(json_str)

                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(body_bytes)))
                self._send_cors_headers()
                self.end_headers()
                self.wfile.write(body_bytes)

            else:
                self.send_response(404)
                self._send_cors_headers()
                self.end_headers()

        except _SOCKET_ERRORS:
            pass
        except Exception as ex:
            try:
                err_dict = {"status": "error", "message": str(ex)}
                err_bytes = _to_bytes(json.dumps(err_dict))
                self.send_response(500)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(err_bytes)))
                self._send_cors_headers()
                self.end_headers()
                self.wfile.write(err_bytes)
            except Exception:
                pass


class StudioHttpServer(object):
    """
    Embedded HTTP micro-server managing local lifecycle for the 3D WebGL Studio.
    """

    def __init__(self, state_provider_cb=None, command_handler_cb=None, host="127.0.0.1", port=0):
        """
        Initializes the Studio HTTP server.

        Args:
            state_provider_cb (callable, optional): Returns current state dict.
            command_handler_cb (callable, optional): Handles incoming command dict.
            host (str): Bind host (default "127.0.0.1").
            port (int): Bind port (0 for automatic ephemeral port assignment).
        """
        self.state_provider_cb = state_provider_cb
        self.command_handler_cb = command_handler_cb
        self.host = host
        self.port = int(port or 0)
        self.actual_port = 0
        self.server = None
        self.thread = None
        self.lock = threading.Lock()

    def get_state(self):
        """Fetches active state from provider callback or returns fallback."""
        if self.state_provider_cb is not None:
            try:
                res = self.state_provider_cb()
                if isinstance(res, dict):
                    return res
            except Exception as ex:
                return {"status": "error", "message": str(ex), "cluster_regions": [], "walls": []}
        return {"status": "ok", "cluster_regions": [], "walls": []}

    def handle_command(self, cmd_dict):
        """Dispatches incoming command to handler callback."""
        if self.command_handler_cb is not None:
            try:
                res = self.command_handler_cb(cmd_dict)
                if isinstance(res, dict):
                    return res
                return {"status": "ok", "result": res}
            except Exception as ex:
                return {"status": "error", "message": str(ex)}
        return {"status": "ok", "received": cmd_dict}

    def start(self):
        """
        Starts the HTTP server daemon thread.

        Returns:
            str: The local studio URL (e.g. "http://127.0.0.1:51234/").
        """
        with self.lock:
            if self.server is not None:
                return self.get_url()

            srv = _ThreadedHTTPServer((self.host, self.port), _StudioRequestHandler)
            srv.studio_server = self
            self.server = srv
            self.actual_port = srv.server_address[1]

            t = threading.Thread(target=self._serve_loop)
            t.daemon = True
            self.thread = t
            t.start()
            return self.get_url()

    def _serve_loop(self):
        """Internal daemon loop running serve_forever."""
        try:
            if self.server:
                self.server.serve_forever(poll_interval=0.25)
        except Exception:
            pass

    def stop(self):
        """Safely stops and terminates the HTTP server."""
        with self.lock:
            srv = self.server
            th = self.thread
            self.server = None
            self.thread = None
            self.actual_port = 0

            if srv is not None:
                try:
                    srv.shutdown()
                except Exception:
                    pass
                try:
                    srv.server_close()
                except Exception:
                    pass

            if th is not None and th.is_alive():
                try:
                    th.join(1.5)
                except Exception:
                    pass

    def get_url(self):
        """Returns the full HTTP URL or empty string if not running."""
        if self.server is not None and self.actual_port > 0:
            return "http://{}:{}/".format(self.host, self.actual_port)
        return ""

    def open_in_browser(self):
        """
        Launches the studio in Microsoft Edge or Google Chrome application mode (--app=),
        falling back to the default system browser.

        Returns:
            bool: True if browser was launched successfully.
        """
        url = self.get_url()
        if not url:
            url = self.start()
        if not url:
            return False

        prog_files = os.environ.get("PROGRAMFILES", "C:\\Program Files")
        prog_files_x86 = os.environ.get("PROGRAMFILES(X86)", "C:\\Program Files (x86)")
        local_app_data = os.environ.get("LOCALAPPDATA", "")

        candidate_browsers = [
            os.path.join(prog_files, "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(prog_files_x86, "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(local_app_data, "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(prog_files, "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(prog_files_x86, "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(local_app_data, "Google", "Chrome", "Application", "chrome.exe"),
        ]

        for b_path in candidate_browsers:
            if b_path and os.path.exists(b_path):
                try:
                    subprocess.Popen([b_path, "--app=" + url])
                    return True
                except Exception:
                    pass

        try:
            import webbrowser
            webbrowser.open(url)
            return True
        except Exception:
            return False
