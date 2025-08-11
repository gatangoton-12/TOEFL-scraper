# TOEFL_rails/app/controllers/toefls_controller.rb 
require "open3"

class ToeflsController < ApplicationController

  def index
  end

  def prepare
    url   = params[:url].to_s
    token = params[:token].to_s

    python_path = Rails.root.join("python", "gen_pdf.py").to_s

    stdout, stderr, status = Open3.capture3("python3", python_path, url)

      dir = Rails.root.join("tmp", "toefls")
      FileUtils.mkdir_p(dir)
      File.binwrite(dir.join("#{token}.pdf"), stdout)
      redirect_to toefls_path(token: token)
  end

  def download
    token = params[:token].to_s
    pdf_path = Rails.root.join("tmp", "toefls", "#{token}.pdf")
    pdf_data = File.binread(pdf_path)
    File.delete(pdf_path)
    send_data pdf_data, filename: "result.pdf", type: "application/pdf"
  end
end
