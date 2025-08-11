# TOEFL_rails/app/controllers/toefls_controller.rb
require "open3"

class ToeflsController < ApplicationController
  skip_before_action :verify_authenticity_token, only: [:prepare]

  def index
    @url = params[:url].to_s
    @token = SecureRandom.hex(16) if @url.present?
  end

  def prepare
    url = params[:url].to_s
    token = params[:token].to_s
    
    return render json: { error: "Invalid parameters" } if url.blank? || token.blank?
    
    python_path = Rails.root.join("python", "gen_pdf.py").to_s

    # バックグラウンでPDF生成

    begin
      stdout, stderr, status = Open3.capture3("python3", python_path, url)
      
      if status.success?
        # tmpディレクトリにトークン名でPDFを保存
        dir = Rails.root.join("tmp", "toefls")
        FileUtils.mkdir_p(dir)
        File.binwrite(dir.join("#{token}.pdf"), stdout)
        Rails.logger.info "PDF generated successfully for token: #{token}"
      else
        Rails.logger.error "Python script failed: #{stderr}"
      end
    rescue => e
      Rails.logger.error "PDF generation error: #{e.message}"
      end

    render json: { ok: true }
  end

  def download
    url = params[:url].to_s
    token = params[:token].to_s
    
    # まずtmpから取得を試みる
    pdf_path = Rails.root.join("tmp", "toefls", "#{token}.pdf")
    
    if File.exist?(pdf_path)
      pdf_data = File.binread(pdf_path)
      File.delete(pdf_path) # ダウンロード後に削除
      send_data pdf_data, filename: "result.pdf", type: "application/pdf"
    else
      # tmpにない場合は直接実行
      python_path = Rails.root.join("python", "gen_pdf.py").to_s
      
      begin
        stdout, stderr, status = Open3.capture3("python3", python_path, url)
        
        if status.success? && stdout.present?
          send_data stdout, filename: "result.pdf", type: "application/pdf"
        else
          Rails.logger.error "Python script failed: #{stderr}"
          redirect_to root_path, alert: "PDFの生成に失敗しました。"
        end
      rescue => e
        Rails.logger.error "PDF generation error: #{e.message}"
        redirect_to root_path, alert: "PDFの生成でエラーが発生しました。"
      end
    end
  end
end