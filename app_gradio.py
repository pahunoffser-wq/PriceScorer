import gradio as gr
from app import app as fastapi_app

demo = gr.Blocks()
app = gr.mount_gradio_app(fastapi_app, demo, path="/gradio")
