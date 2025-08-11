# TOEFL_rails/config/routes.rb
Rails.application.routes.draw do
  get  'toefls',           to: 'toefls#index'
  post 'toefls/prepare',   to: 'toefls#prepare'
  get  'toefls/download',  to: 'toefls#download'
  root 'toefls#index'
end
