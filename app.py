from flask import Flask, render_template, request

app = Flask(__name__)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/show_message', methods=['POST'])
def show_message():
    return render_template('index.html', show_message=True)

if __name__ == '__main__':
    app.run(debug=True)